import type {
  SpreadsheetCellRange,
  SpreadsheetCommentAnchor,
  WorkbookSnapshot,
} from "./types";
type SurfaceTarget =
  | { kind: "cell"; anchor: SpreadsheetCommentAnchor }
  | { kind: "sheet"; sheetId: string };
type SurfaceItem = {
  target: SurfaceTarget;
  label: string;
  value: string;
  page?: number;
  objectType?: string;
  position?: [unknown, unknown];
  // Position is relative to siblings present on both sides.
  parent?: string;
  properties: unknown;
};

type SurfaceIndex = Map<string, SurfaceItem>;
function appendItem(
  index: SurfaceIndex,
  id: string[],
  item: SurfaceItem,
  limit: number,
) {
  if (index.size >= limit) throw Error("Snapshot comparison limit");
  const key = JSON.stringify(id);
  if (index.has(key)) throw Error("Duplicate snapshot item");
  index.set(key, item);
}

function address(row: number, column: number) {
  let letters = "";
  for (let n = column + 1; n > 0; n = Math.floor((n - 1) / 26))
    letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  return letters + (row + 1);
}

export function sheetIndex(
  book: WorkbookSnapshot,
  capture: (range: SpreadsheetCellRange) => SpreadsheetCommentAnchor | null,
  limit = Infinity,
) {
  const index: SurfaceIndex = new Map();
  const add = (map: SurfaceIndex, id: string[], item: SurfaceItem) =>
    appendItem(map, id, item, limit);
  for (const sheetId of book.sheetOrder) {
    const sheet = book.sheets[sheetId]!;
    const { name, rowCount, columnCount, mergeData, hidden, freeze } = sheet;
    add(index, [sheetId], {
      target: { kind: "sheet", sheetId },
      parent: "workbook",
      label: String(name),
      value: `${rowCount} × ${columnCount}`,
      properties: { name, rowCount, columnCount, mergeData, hidden, freeze },
    });
    // Only inspect populated cells. Coordinates label the individual snapshot,
    // never identify the same record across row insertions or sorting.
    const cells = sheet.cellData;
    if (!cells) continue;
    for (const r in cells) {
      const row = Number(r),
        values = cells[row];
      for (const c in values) {
        const column = Number(c),
          cell = values[column];
        if (!cell) continue;
        const { f, p, s, v, t, custom } = cell;
        if (f == null && p == null && s == null && v == null && custom == null)
          continue;
        const anchor = capture({
          sheetId,
          startRow: row,
          endRow: row,
          startColumn: column,
          endColumn: column,
        });
        if (!anchor) throw Error("Unresolved cell identity");
        const style = typeof s === "string" ? book.styles[s] : s;
        add(index, [sheetId, anchor.startRowId, anchor.startColumnId], {
          target: { kind: "cell", anchor },
          label: `${name} · ${address(row, column)}`,
          value: String(f ?? p?.body?.dataStream ?? v ?? ""),
          // Recalculated formula results aren't edits to the formula.
          properties: {
            f,
            p,
            style,
            custom,
            v: f ? undefined : v,
            t: f ? undefined : t,
          },
        });
      }
    }
  }
  return index;
}
