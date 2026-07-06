import { useEffect, useMemo, useRef, useState } from "react";
import { matrixToHtml, matrixToTsv, parseClipboardPayload } from "../clipboard/clipboard";
import { workbookStore, type VisibleCellSnapshot, type WorkbookSnapshot } from "../store/workbookStore";

type Props = {
  snapshot: WorkbookSnapshot;
};

const HEADER_WIDTH = 48;
const HEADER_HEIGHT = 28;
const BASE_COL_WIDTH = 96;
const BASE_ROW_HEIGHT = 24;

export function SpreadsheetViewport({ snapshot }: Props) {
  const scrollerRef = useRef<HTMLDivElement | null>(null);
  const [editing, setEditing] = useState<VisibleCellSnapshot | null>(null);
  const [draft, setDraft] = useState("");
  const rowHeight = BASE_ROW_HEIGHT * snapshot.viewport.zoom;
  const colWidth = BASE_COL_WIDTH * snapshot.viewport.zoom;
  const totalWidth = HEADER_WIDTH + snapshot.maxCols * colWidth;
  const totalHeight = HEADER_HEIGHT + snapshot.maxRows * rowHeight;
  const activeCell = useMemo(
    () => snapshot.visibleCells.find((cell) => cell.active) ?? null,
    [snapshot.visibleCells],
  );

  useEffect(() => {
    const scroller = scrollerRef.current;
    if (!scroller) {
      return;
    }
    const expectedLeft = (snapshot.viewport.col - 1) * colWidth;
    const expectedTop = (snapshot.viewport.row - 1) * rowHeight;
    if (Math.abs(scroller.scrollLeft - expectedLeft) > colWidth) {
      scroller.scrollLeft = expectedLeft;
    }
    if (Math.abs(scroller.scrollTop - expectedTop) > rowHeight) {
      scroller.scrollTop = expectedTop;
    }
  }, [colWidth, rowHeight, snapshot.viewport.col, snapshot.viewport.row]);

  function commitEdit() {
    if (editing) {
      workbookStore.setCellRaw(editing.address, draft);
      setEditing(null);
    }
  }

  function beginEdit(cell: VisibleCellSnapshot, initialValue?: string) {
    setEditing(cell);
    setDraft(initialValue ?? cell.raw ?? cell.text);
  }

  function writeClipboard(event: React.ClipboardEvent<HTMLDivElement>) {
    const matrix = workbookStore.getSelectionRawMatrix();
    event.clipboardData.setData("text/plain", matrixToTsv(matrix));
    event.clipboardData.setData("text/html", matrixToHtml(matrix));
    event.preventDefault();
  }

  function handlePaste(event: React.ClipboardEvent<HTMLDivElement>) {
    const matrix = parseClipboardPayload({
      text: event.clipboardData.getData("text/plain"),
      html: event.clipboardData.getData("text/html"),
    });
    workbookStore.pasteMatrix(matrix);
    event.preventDefault();
  }

  function handleGridKeyDown(event: React.KeyboardEvent<HTMLDivElement>) {
    const isMod = event.ctrlKey || event.metaKey;
    if (isMod && event.key.toLowerCase() === "z") {
      event.preventDefault();
      if (event.shiftKey) {
        workbookStore.redo();
      } else {
        workbookStore.undo();
      }
      return;
    }
    if (isMod && event.key.toLowerCase() === "y") {
      event.preventDefault();
      workbookStore.redo();
      return;
    }
    if ((event.key === "Backspace" || event.key === "Delete") && !isMod) {
      event.preventDefault();
      workbookStore.clearSelection();
      return;
    }
    if (event.key === "F2" && activeCell) {
      event.preventDefault();
      beginEdit(activeCell);
      return;
    }
    if (event.key === "Enter") {
      event.preventDefault();
      workbookStore.moveSelection(event.shiftKey ? -1 : 1, 0, false, false);
      return;
    }
    if (event.key === "Tab") {
      event.preventDefault();
      workbookStore.moveSelection(0, event.shiftKey ? -1 : 1, false, false);
      return;
    }
    const movement: Record<string, [number, number]> = {
      ArrowUp: [-1, 0],
      ArrowDown: [1, 0],
      ArrowLeft: [0, -1],
      ArrowRight: [0, 1],
    };
    const delta = movement[event.key];
    if (delta) {
      event.preventDefault();
      workbookStore.moveSelection(delta[0], delta[1], event.shiftKey, isMod);
      return;
    }
    if (!isMod && !event.altKey && event.key.length === 1 && activeCell) {
      event.preventDefault();
      beginEdit(activeCell, event.key);
    }
  }

  return (
    <section className="sheetSurface" aria-label="Spreadsheet">
      <div
        ref={scrollerRef}
        className="sheetScroller"
        onScroll={(event) => {
          const target = event.currentTarget;
          workbookStore.setViewport({
            row: Math.floor(target.scrollTop / rowHeight) + 1,
            col: Math.floor(target.scrollLeft / colWidth) + 1,
            width: target.clientWidth,
            height: target.clientHeight,
          });
        }}
        onCopy={writeClipboard}
        onCut={(event) => {
          writeClipboard(event);
          workbookStore.clearSelection();
        }}
        onPaste={handlePaste}
        onKeyDown={handleGridKeyDown}
        tabIndex={0}
      >
        <div className="sheetViewportLayer">
          <svg
            className="sheetSvg"
            width={snapshot.viewport.width}
            height={snapshot.viewport.height}
            role="presentation"
            onMouseDown={(event) => {
              event.preventDefault();
              scrollerRef.current?.focus();
            }}
          >
            <defs>
              <clipPath id="cellTextClip">
                <rect x={HEADER_WIDTH} y={HEADER_HEIGHT} width={snapshot.viewport.width - HEADER_WIDTH} height={snapshot.viewport.height - HEADER_HEIGHT} />
              </clipPath>
            </defs>
            <rect className="gridBackground" x={0} y={0} width={snapshot.viewport.width} height={snapshot.viewport.height} />
            <rect className="cornerHeader" x={0} y={0} width={HEADER_WIDTH} height={HEADER_HEIGHT} />

            <g className="columnHeaders">
              {snapshot.columnHeaders.map((column) => (
                <g key={column.col}>
                  <rect className={column.selected ? "headerCell selectedHeader" : "headerCell"} x={column.x} y={0} width={column.width} height={HEADER_HEIGHT} />
                  <text x={column.x + column.width / 2} y={18} textAnchor="middle">
                    {column.label}
                  </text>
                </g>
              ))}
            </g>

            <g className="rowHeaders">
              {snapshot.rowHeaders.map((row) => (
                <g key={row.row}>
                  <rect className={row.selected ? "headerCell selectedHeader" : "headerCell"} x={0} y={row.y} width={HEADER_WIDTH} height={row.height} />
                  <text x={HEADER_WIDTH - 8} y={row.y + row.height / 2 + 4} textAnchor="end">
                    {row.row}
                  </text>
                </g>
              ))}
            </g>

            <g clipPath="url(#cellTextClip)">
              {snapshot.visibleCells.map((cell) => (
                <g key={cell.a1} onClick={() => workbookStore.selectCell(cell.address)} onDoubleClick={() => beginEdit(cell)}>
                  <rect className={cell.selected ? "cellFill selectedCell" : "cellFill"} x={cell.x} y={cell.y} width={cell.width} height={cell.height} />
                  <rect className={cell.merged ? "cellBorder mergedCell" : "cellBorder"} x={cell.x} y={cell.y} width={cell.width} height={cell.height} />
                  {cell.comment ? <polygon className="commentIndicator" points={`${cell.x + cell.width - 8},${cell.y + 1} ${cell.x + cell.width - 1},${cell.y + 1} ${cell.x + cell.width - 1},${cell.y + 8}`} /> : null}
                  {cell.formula ? <polygon className="formulaIndicator" points={`${cell.x + cell.width - 16},${cell.y + 1} ${cell.x + cell.width - 9},${cell.y + 1} ${cell.x + cell.width - 9},${cell.y + 8}`} /> : null}
                  {cell.text ? (
                    <text className="cellText" x={cell.x + 7} y={cell.y + cell.height / 2 + 4}>
                      {cell.text}
                    </text>
                  ) : null}
                  {cell.active ? <rect className="activeCell" x={cell.x + 1} y={cell.y + 1} width={cell.width - 2} height={cell.height - 2} /> : null}
                </g>
              ))}
            </g>

            {activeCell ? (
              <rect
                className="fillHandle"
                x={activeCell.x + activeCell.width - 5}
                y={activeCell.y + activeCell.height - 5}
                width={6}
                height={6}
              />
            ) : null}

            {snapshot.freezePane.frozenCols > 0 ? (
              <line className="freezeLine" x1={snapshot.freezePane.x} y1={HEADER_HEIGHT} x2={snapshot.freezePane.x} y2={snapshot.viewport.height} />
            ) : null}
            {snapshot.freezePane.frozenRows > 0 ? (
              <line className="freezeLine" x1={HEADER_WIDTH} y1={snapshot.freezePane.y} x2={snapshot.viewport.width} y2={snapshot.freezePane.y} />
            ) : null}
            {activeCell?.spillRange ? (
              <rect
                className="spillRange"
                x={activeCell.x}
                y={activeCell.y}
                width={activeCell.spillWidth ?? activeCell.width}
                height={activeCell.spillHeight ?? activeCell.height}
              />
            ) : null}
          </svg>

          <div className="ariaGrid" role="grid" aria-rowcount={snapshot.maxRows} aria-colcount={snapshot.maxCols} aria-activedescendant={`cell-${activeCell?.a1 ?? "A1"}`}>
            <div role="row">
              <span role="gridcell" id={`cell-${activeCell?.a1 ?? "A1"}`}>
                {activeCell ? `${activeCell.a1} ${activeCell.text}` : "A1"}
              </span>
            </div>
          </div>

          {editing ? (
            <textarea
              className="cellEditor"
              style={{
                left: editing.x,
                top: editing.y,
                width: editing.width,
                height: Math.max(editing.height, 32),
              }}
              value={draft}
              autoFocus
              onChange={(event) => setDraft(event.target.value)}
              onBlur={commitEdit}
              onKeyDown={(event) => {
                if (event.key === "Enter" && !event.shiftKey) {
                  event.preventDefault();
                  commitEdit();
                }
                if (event.key === "Escape") {
                  event.preventDefault();
                  setEditing(null);
                }
              }}
            />
          ) : null}
        </div>
        <div className="sheetScrollExtent" style={{ width: totalWidth, height: totalHeight }} aria-hidden="true" />
      </div>
      <div className="sheetTabs">
        {snapshot.sheets.map((sheet) => (
          <button
            className={sheet.active ? "sheetTab active" : "sheetTab"}
            type="button"
            aria-current={sheet.active ? "page" : undefined}
            key={sheet.id}
            onClick={() => workbookStore.switchSheet(sheet.id)}
          >
            {sheet.name}
          </button>
        ))}
      </div>
    </section>
  );
}
