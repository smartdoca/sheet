export * from "./sheet-touch-pan";

export * from "./sheet-keyboard-guard";

export * from "./sheet-double-tap";

export * from "./sheet-image-height";

export {
  commitCellEdit,
  startCellEditing,
  useSheetFindDialog,
  refreshSheetView,
  captureCustomCell,
} from "./actions";

export { capturePasteTarget, PasteTargetError } from "./actions";

import type { SpreadsheetCellRange } from "./types";

/** Current visual rows of a resolved comment. Column splits can repeat a row interval. */
export function summarizeCommentRows(ranges: readonly SpreadsheetCellRange[]) {
  const ordered = [...ranges].sort((a, b) => a.startRow - b.startRow);
  if (!ordered.length) return null;
  const start = ordered[0].startRow;
  let end = ordered[0].endRow;
  let count = end - start + 1;
  for (const range of ordered.slice(1)) {
    const first = Math.max(range.startRow, end + 1);
    if (range.endRow >= first) count += range.endRow - first + 1;
    end = Math.max(end, range.endRow);
  }
  return count === end - start + 1
    ? { start: start + 1, end: end + 1 }
    : { count };
}
