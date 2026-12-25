import { useEffect, useRef } from "react";
import type {
  SpreadsheetEditorHandle,
  SpreadsheetCellRange,
  SpreadsheetCommentAnchor,
  SpreadsheetFacade,
} from "./types";
/** The engine's own operation for opening the selected cell, which its double click runs. */
const SHOW_CELL_EDITOR = "sheet.operation.set-cell-edit-visible";
/** The engine names its input events; this one is a double click. */
const DOUBLE_CLICK = 3;

/**
 * Opens the selected cell for editing in the engine, as a double click on that cell would.
 * The answer is false when nothing could be opened.
 */
export async function startCellEditing(
  handle: SpreadsheetEditorHandle,
): Promise<boolean> {
  const api = handle.getRuntime()?.univerAPI;
  const unitId = api?.getActiveWorkbook()?.getWorkbook?.()?.getUnitId();
  if (!api || !unitId) return false;
  return api.executeCommand<object, boolean>(SHOW_CELL_EDITOR, {
    visible: true,
    eventType: DOUBLE_CLICK,
    unitId,
  });
}

/** Native scrollToCell subtracts frozen *indices*. Hidden or differently sized
 * rows/columns make that origin land underneath the frozen pane. Scroll using
 * the current pane's pixel dimensions instead; this is a view command only. */
export async function revealFrozenRange(
  api: SpreadsheetFacade | undefined,
  range: SpreadsheetCellRange,
) {
  const sheet = api
    ?.getActiveWorkbook()
    ?.getWorkbook?.()
    ?.getSheetBySheetId(range.sheetId);
  if (!api || !sheet) return;
  const freeze = sheet.getConfig().freeze;
  const params: {
    sheetViewStartRow?: number;
    sheetViewStartColumn?: number;
    offsetX?: number;
    offsetY?: number;
  } = {};
  if (freeze.ySplit > 0 && range.startRow >= freeze.startRow) {
    let height = 0;
    for (
      let row = freeze.startRow - freeze.ySplit;
      row < freeze.startRow;
      row++
    )
      if (sheet.getRowVisible(row)) height += sheet.getRowHeight(row);
    params.sheetViewStartRow = range.startRow;
    params.offsetY = -height;
  }
  if (freeze.xSplit > 0 && range.startColumn >= freeze.startColumn) {
    let width = 0;
    for (
      let column = freeze.startColumn - freeze.xSplit;
      column < freeze.startColumn;
      column++
    )
      if (sheet.getColVisible(column)) width += sheet.getColumnWidth(column);
    params.sheetViewStartColumn = range.startColumn;
    params.offsetX = -width;
  }
  if (Object.keys(params).length)
    await api.executeCommand("sheet.command.scroll-view", params);
}

export function useSheetFindDialog(
  handle: SpreadsheetEditorHandle,
  canEdit: boolean,
) {
  const cancelPending = useRef<(() => void) | null>(null);
  useEffect(() => () => cancelPending.current?.(), [handle, canEdit]);
  return async (replace: boolean) => {
    cancelPending.current?.();
    const runtime = handle.getRuntime();
    if (!runtime) return false;
    // Sheet exposes a subset of the installed Univer facade. The grid renders
    // before the find provider registers in onSteady. Earlier commands report
    // success but show no dialog.
    const api = runtime.univerAPI as typeof runtime.univerAPI & {
      getCurrentLifecycleStage(): number;
      Enum: { LifecycleStages: { Steady: number } };
    };
    const ready = () =>
      api.getCurrentLifecycleStage() >= api.Enum.LifecycleStages.Steady;
    if (!ready()) {
      const requested = await new Promise<boolean>((resolve) => {
        const finish = (open: boolean) => {
          subscription.dispose();
          window.removeEventListener("pointerdown", cancel, true);
          window.removeEventListener("keydown", cancel, true);
          window.removeEventListener("blur", cancel);
          cancelPending.current = null;
          resolve(open);
        };
        const cancel = () => finish(false);
        const subscription = api.addEvent("LifeCycleChanged", () => {
          if (ready()) finish(true);
        });
        cancelPending.current = cancel;
        window.addEventListener("pointerdown", cancel, true);
        window.addEventListener("keydown", cancel, true);
        window.addEventListener("blur", cancel);
      });
      if (!requested || handle.getRuntime()?.univerAPI !== api) return;
    }
    return (
      (await api.executeCommand(
        replace && canEdit
          ? "ui.operation.open-replace-dialog"
          : "ui.operation.open-find-dialog",
      )) !== false
    );
  };
}
export function refreshSheetView(handle: SpreadsheetEditorHandle | null) {
  handle
    ?.getRuntime()
    ?.univerAPI.getActiveWorkbook()
    ?.getActiveSheet()
    .refreshCanvas();
}
export function captureCustomCell(
  handle: SpreadsheetEditorHandle,
  selection: SpreadsheetCellRange,
  property: string,
  isLive: () => boolean,
) {
  if (
    !isLive() ||
    selection.startRow !== selection.endRow ||
    selection.startColumn !== selection.endColumn
  )
    return null;
  const anchor: SpreadsheetCommentAnchor | null = handle.captureCommentAnchor();
  if (!anchor) return null;
  const read = (range: SpreadsheetCellRange) =>
    handle
      .getRuntime()
      ?.univerAPI.getActiveWorkbook()
      ?.getWorkbook?.()
      ?.getSheetBySheetId(range.sheetId)
      ?.getCell(range.startRow, range.startColumn);
  const original = read(selection);
  const fingerprint = (cell: ReturnType<typeof read>) =>
    JSON.stringify({
      v: cell?.v,
      f: cell?.f,
      p: cell?.p,
      custom: cell?.custom,
    });
  const expected = fingerprint(original);
  const payload = original?.custom?.[property];

  const target = () => {
    if (!isLive() || handle.getFormatState().editing)
      throw Error("Editor unavailable");
    const resolved = handle.resolveCommentAnchor(anchor);
    if (!resolved || fingerprint(read(resolved)) !== expected)
      throw Error("Cell changed or removed");
    const sheet = handle
      .getRuntime()
      ?.univerAPI.getActiveWorkbook()
      ?.getSheets()
      .find((sheet) => sheet.getSheetId() === resolved.sheetId);
    if (!sheet) throw Error("Worksheet removed");
    return sheet.getRange(resolved.startRow, resolved.startColumn, 1, 1);
  };
  return {
    payload,
    commit(next: unknown, text: string) {
      const range = target();
      range.setValue({
        v: text,
        f: null,
        p: null,
        t: 1,
        // Keep the native text projection inside this canvas-backed cell.
        s: { ...range.getCellStyleData(), tb: 2 },
        custom: { [property]: next },
      });
    },
    remove() {
      target().setValue({ v: null, f: null, p: null, custom: null });
    },
  };
}

export class PasteTargetError extends Error {
  constructor(
    readonly reason: "selectionChanged" | "unavailable" | "captureFailed",
  ) {
    super(reason);
  }
}

/** Retain a caret synchronously if a native draft already owns the paste. */
export async function capturePasteTarget(
  handle: SpreadsheetEditorHandle,
  native: import("./inlineTypes").SpreadsheetNativeText,
  r: SpreadsheetCellRange,
  alive: () => boolean,
) {
  const matches = () => {
    const s = handle.getSelection();
    return (
      s &&
      s.sheetId === r.sheetId &&
      s.startRow === r.startRow &&
      s.endRow === r.endRow &&
      s.startColumn === r.startColumn &&
      s.endColumn === r.endColumn
    );
  };
  let target = native.getState() ? native.capture() : null;
  if (!target) {
    if (!matches()) throw new PasteTargetError("selectionChanged");
    await native.begin();
    for (let n = 0; n < 10 && alive() && matches() && !native.getState(); n++)
      await new Promise<void>((resolve) =>
        requestAnimationFrame(() => resolve()),
      );
    const state = native.getState();
    if (!alive()) return null;
    if (
      !matches() ||
      !state ||
      state.cell.sheetId !== r.sheetId ||
      state.cell.row !== r.startRow ||
      state.cell.column !== r.startColumn
    )
      throw new PasteTargetError("unavailable");
    target = native.capture();
  }
  if (!target) throw new PasteTargetError("captureFailed");
  return target;
}

export async function commitCellEdit(handle: SpreadsheetEditorHandle | null) {
  if (!handle) return false;
  const draft = handle.getNativeText();
  if (!draft?.getState()) return true;
  // Sheet exposes a narrower workbook type than the installed Univer UI facade.
  // endEditingAsync(true) submits the native draft through normal cell validation.
  const book = handle.getRuntime()?.univerAPI.getActiveWorkbook();
  if (
    !book ||
    !("endEditingAsync" in book) ||
    typeof book.endEditingAsync !== "function"
  )
    return false;
  return (await book.endEditingAsync(true)) && !draft.getState();
}
