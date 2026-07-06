import {
  Button,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  Field,
  FluentProvider,
  Input,
  Select,
  Tab,
  TabList,
  Textarea,
  Toolbar,
  ToolbarButton,
  Tooltip,
  makeStyles,
  tokens,
  webDarkTheme,
  webLightTheme,
} from "@fluentui/react-components";
import {
  ArrowDownloadRegular,
  ArrowRedoRegular,
  ArrowSortRegular,
  ArrowUndoRegular,
  CalculatorRegular,
  ClipboardPasteRegular,
  CodeRegular,
  CommentRegular,
  CopyRegular,
  CutRegular,
  DeveloperBoardSearchRegular,
  DocumentTableRegular,
  FilterRegular,
  FolderOpenRegular,
  PlayRegular,
  SaveCopyRegular,
  SaveRegular,
  SearchRegular,
  TableRegular,
  TableCellsMergeRegular,
  TextFontRegular,
  TextAlignCenterRegular,
  TextAlignLeftRegular,
  TextAlignRightRegular,
  TextNumberFormatRegular,
  SquareTextArrowRepeatAllRegular,
  WindowRegular,
  WindowTextRegular,
  ZoomInRegular,
  ZoomOutRegular,
} from "@fluentui/react-icons";
import { useCallback, useEffect, useMemo, useState, type ReactNode } from "react";
import { matrixToTsv, parseClipboardPayload } from "./clipboard/clipboard";
import { dispatchCommand } from "./commands/commandBus";
import { connectWorkbookAutosave } from "./file/autoSave";
import type { LocalFontState } from "./fonts/localFonts";
import { runMacro } from "./macro/macroHost";
import type { MacroDiagnostic, MacroManifest } from "./macro/types";
import { toA1 } from "./model/addresses";
import { numberFormatPresets, type NumberFormatPreset } from "./model/styleEditing";
import { workbookStore } from "./store/workbookStore";
import { useWorkbookSnapshot } from "./store/useWorkbookSnapshot";
import { SpreadsheetViewport } from "./ui/SpreadsheetViewport";

type RibbonTabKey = "file" | "home" | "insert" | "pageLayout" | "formulas" | "data" | "review" | "view" | "developer";

const RIBBON_TABS: { key: RibbonTabKey; label: string }[] = [
  { key: "file", label: "File" },
  { key: "home", label: "Home" },
  { key: "insert", label: "Insert" },
  { key: "pageLayout", label: "Page Layout" },
  { key: "formulas", label: "Formulas" },
  { key: "data", label: "Data" },
  { key: "review", label: "Review" },
  { key: "view", label: "View" },
  { key: "developer", label: "Developer" },
];

function presetForNumberFormat(format?: string): NumberFormatPreset {
  if (!format) {
    return "general";
  }
  if (format === "@") {
    return "text";
  }
  if (format.includes("%")) {
    return "percent";
  }
  if (format.includes("$")) {
    return "currency";
  }
  if (/[dmyhs]/i.test(format)) {
    return "date";
  }
  if (format.includes(".")) {
    return "number";
  }
  if (format.includes("0") || format.includes("#")) {
    return "integer";
  }
  return "general";
}

const useStyles = makeStyles({
  app: {
    height: "100vh",
    display: "grid",
    gridTemplateRows: "auto auto auto 1fr auto",
    backgroundColor: tokens.colorNeutralBackground2,
    color: tokens.colorNeutralForeground1,
  },
  titleBar: {
    minHeight: "44px",
    display: "grid",
    gridTemplateColumns: "minmax(180px, 1fr) auto auto",
    alignItems: "center",
    gap: "10px",
    padding: "0 12px",
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  brand: {
    display: "flex",
    flexDirection: "column",
    gap: "2px",
    minWidth: 0,
  },
  workbookName: {
    fontSize: "14px",
    fontWeight: 600,
    lineHeight: "18px",
    overflow: "hidden",
    textOverflow: "ellipsis",
    whiteSpace: "nowrap",
  },
  fileName: {
    fontSize: "12px",
    color: tokens.colorNeutralForeground3,
  },
  quickAccess: {
    display: "flex",
    alignItems: "center",
    minWidth: 0,
  },
  ribbon: {
    display: "grid",
    gridTemplateRows: "auto auto",
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  ribbonTabs: {
    padding: "2px 10px 0",
  },
  ribbonPanel: {
    minHeight: "92px",
    display: "flex",
    alignItems: "stretch",
    gap: "0",
    overflowX: "auto",
    padding: "6px 10px 7px",
  },
  ribbonGroup: {
    minWidth: "104px",
    display: "grid",
    gridTemplateRows: "1fr auto",
    gap: "4px",
    padding: "0 10px",
    borderRight: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  ribbonGroupBody: {
    display: "flex",
    alignItems: "center",
    gap: "6px",
    minHeight: "58px",
  },
  ribbonStack: {
    display: "grid",
    gap: "4px",
  },
  ribbonFields: {
    display: "grid",
    gap: "5px",
    minWidth: "160px",
  },
  ribbonGroupLabel: {
    minHeight: "16px",
    textAlign: "center",
    fontSize: "11px",
    lineHeight: "14px",
    color: tokens.colorNeutralForeground3,
    overflow: "hidden",
    textOverflow: "ellipsis",
    whiteSpace: "nowrap",
  },
  ribbonLargeButton: {
    minWidth: "62px",
    minHeight: "54px",
    flexDirection: "column",
    gap: "2px",
  },
  formulaBarRow: {
    display: "grid",
    gridTemplateColumns: "1fr",
    gap: "8px",
    alignItems: "center",
    padding: "5px 10px",
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  formulaBar: {
    display: "grid",
    gridTemplateColumns: "96px 28px minmax(160px, 1fr) auto",
    gap: "8px",
    alignItems: "center",
    minWidth: 0,
  },
  formulaGlyph: {
    fontSize: "16px",
    fontWeight: 600,
    color: tokens.colorNeutralForeground3,
    textAlign: "center",
  },
  nameBox: {
    fontVariantNumeric: "tabular-nums",
  },
  workspace: {
    display: "grid",
    gridTemplateColumns: "1fr 300px",
    minHeight: 0,
  },
  sidePanel: {
    borderLeft: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
    minWidth: 0,
    overflow: "auto",
  },
  panelSection: {
    padding: "12px",
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  panelTitle: {
    fontSize: "12px",
    fontWeight: 700,
    textTransform: "uppercase",
    color: tokens.colorNeutralForeground3,
    marginBottom: "8px",
  },
  metricGrid: {
    display: "grid",
    gridTemplateColumns: "1fr auto",
    rowGap: "6px",
    columnGap: "12px",
    fontSize: "12px",
  },
  statusBar: {
    minHeight: "30px",
    display: "grid",
    gridTemplateColumns: "1fr auto auto",
    gap: "12px",
    alignItems: "center",
    padding: "0 10px",
    borderTop: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
    fontSize: "12px",
  },
  diagnostics: {
    display: "grid",
    gap: "6px",
    fontSize: "12px",
  },
  buttonRow: {
    display: "flex",
    flexWrap: "wrap",
    gap: "6px",
  },
  searchSummary: {
    minHeight: "18px",
    color: tokens.colorNeutralForeground3,
  },
  formatDialogContent: {
    display: "grid",
    gap: "12px",
    minWidth: "320px",
  },
  formatSummary: {
    display: "grid",
    gridTemplateColumns: "auto 1fr",
    gap: "6px 12px",
    fontSize: "12px",
  },
  diagnostic: {
    padding: "6px 8px",
    borderRadius: "6px",
    backgroundColor: tokens.colorNeutralBackground3,
  },
});

export function App() {
  const styles = useStyles();
  const snapshot = useWorkbookSnapshot();
  const [dark, setDark] = useState(false);
  const [ribbonTab, setRibbonTab] = useState<RibbonTabKey>("home");
  const [formatDialogOpen, setFormatDialogOpen] = useState(false);
  const [validationDialogOpen, setValidationDialogOpen] = useState(false);
  const [conditionalDialogOpen, setConditionalDialogOpen] = useState(false);
  const [numberFormatDraft, setNumberFormatDraft] = useState<NumberFormatPreset>("general");
  const [validationTypeDraft, setValidationTypeDraft] = useState<"list" | "decimal" | "whole">("list");
  const [validationListDraft, setValidationListDraft] = useState("Open,Closed");
  const [validationMinimumDraft, setValidationMinimumDraft] = useState("0");
  const [validationMaximumDraft, setValidationMaximumDraft] = useState("1");
  const [conditionalThresholdDraft, setConditionalThresholdDraft] = useState("1000");
  const [formulaDraft, setFormulaDraft] = useState(snapshot.formulaText);
  const [commentDraft, setCommentDraft] = useState(snapshot.activeComment?.text ?? "");
  const [findDraft, setFindDraft] = useState(snapshot.search.query);
  const [replaceDraft, setReplaceDraft] = useState("");
  const [jumpDraft, setJumpDraft] = useState(toA1(snapshot.selection.active));
  const [rowHeightDraft, setRowHeightDraft] = useState(String(snapshot.layout.rowHeight));
  const [columnWidthDraft, setColumnWidthDraft] = useState(String(snapshot.layout.columnWidth));
  const [filterDraft, setFilterDraft] = useState("");
  const [fontState, setFontState] = useState<LocalFontState | null>(null);
  const [macroDiagnostics, setMacroDiagnostics] = useState<MacroDiagnostic[]>([]);

  useEffect(() => connectWorkbookAutosave(workbookStore), []);

  useEffect(() => {
    setFormulaDraft(snapshot.formulaText);
  }, [snapshot.formulaText]);

  useEffect(() => {
    setCommentDraft(snapshot.activeComment?.text ?? "");
  }, [snapshot.activeComment?.id, snapshot.activeComment?.text, snapshot.selection.active]);

  useEffect(() => {
    setJumpDraft(toA1(snapshot.selection.active));
  }, [snapshot.selection.active]);

  useEffect(() => {
    setRowHeightDraft(String(snapshot.layout.rowHeight));
  }, [snapshot.layout.activeRow, snapshot.layout.rowHeight]);

  useEffect(() => {
    setColumnWidthDraft(String(snapshot.layout.columnWidth));
  }, [snapshot.layout.activeCol, snapshot.layout.columnWidth]);

  useEffect(() => {
    if (formatDialogOpen) {
      setNumberFormatDraft(presetForNumberFormat(snapshot.activeCellStyle?.numberFormat));
    }
  }, [formatDialogOpen, snapshot.activeCellStyle?.numberFormat]);

  useEffect(() => {
    if (validationDialogOpen) {
      const activeValidation = snapshot.activeDataValidation;
      setValidationTypeDraft(activeValidation?.type ?? "list");
      setValidationListDraft(activeValidation?.type === "list" ? activeValidation.values.join(", ") : "Open,Closed");
      setValidationMinimumDraft(activeValidation?.type === "decimal" || activeValidation?.type === "whole" ? String(activeValidation.minimum) : "0");
      setValidationMaximumDraft(activeValidation?.type === "decimal" || activeValidation?.type === "whole" ? String(activeValidation.maximum) : "1");
    }
  }, [snapshot.activeDataValidation, validationDialogOpen]);

  useEffect(() => {
    if (conditionalDialogOpen) {
      setConditionalThresholdDraft(snapshot.activeConditionalFormat?.formula ?? "1000");
    }
  }, [conditionalDialogOpen, snapshot.activeConditionalFormat?.formula]);

  const macroManifest = useMemo<MacroManifest>(
    () => ({
      id: "sample-write-status",
      name: "Write active cell note",
      language: "javascript",
      permissions: ["workbook.read", "workbook.write", "ui.notify"],
      timeoutMs: 5_000,
      maxApiCalls: 20,
    }),
    [],
  );

  const runSampleMacro = useCallback(async () => {
    const active = snapshot.selection.active;
    const source = `
export async function run(api) {
  const current = await api.getCell(${JSON.stringify(active)});
  await api.log("Active cell was " + current);
  await api.setCell({ sheetId: ${JSON.stringify(active.sheetId)}, row: ${active.row}, col: ${active.col + 1} }, "Macro wrote next cell");
  await api.notify("Macro completed in worker");
}
`;
    try {
      const result = await runMacro(source, macroManifest);
      setMacroDiagnostics(result.diagnostics);
    } catch (error) {
      setMacroDiagnostics([{ level: "error", message: error instanceof Error ? error.message : "Macro failed" }]);
    }
  }, [macroManifest, snapshot.selection.active]);

  const commandContext = {
    onFonts: setFontState,
    onMacro: runSampleMacro,
  };

  function submitFormula() {
    workbookStore.setActiveRaw(formulaDraft);
    setFormulaDraft(workbookStore.getSnapshot().formulaText);
  }

  async function copySelection() {
    if (!navigator.clipboard?.writeText) {
      workbookStore.setStatus("Clipboard write is not available");
      return;
    }
    await navigator.clipboard.writeText(matrixToTsv(workbookStore.getSelectionRawMatrix()));
    workbookStore.setStatus("Copied selection");
  }

  async function cutSelection() {
    await copySelection();
    workbookStore.clearSelection();
  }

  async function pasteClipboard() {
    if (!navigator.clipboard?.readText) {
      workbookStore.setStatus("Clipboard read is not available");
      return;
    }
    const text = await navigator.clipboard.readText();
    workbookStore.pasteMatrix(parseClipboardPayload({ text, html: "" }));
  }

  function saveComment() {
    workbookStore.setActiveComment(commentDraft);
  }

  function findCells() {
    workbookStore.findCells(findDraft);
  }

  function findNext(direction: 1 | -1) {
    if (snapshot.search.query !== findDraft.trim()) {
      workbookStore.findCells(findDraft);
      return;
    }
    workbookStore.findNext(direction);
  }

  function replaceCurrent() {
    if (snapshot.search.query !== findDraft.trim()) {
      workbookStore.findCells(findDraft);
      return;
    }
    workbookStore.replaceCurrentSearch(replaceDraft);
  }

  function replaceAll() {
    workbookStore.replaceAllSearch(findDraft, replaceDraft);
  }

  function jumpToCell() {
    workbookStore.goToReference(jumpDraft);
  }

  function applyRowHeight() {
    const value = Number(rowHeightDraft);
    if (!Number.isFinite(value)) {
      workbookStore.setStatus("Invalid row height");
      return;
    }
    workbookStore.setActiveRowHeight(value);
  }

  function applyColumnWidth() {
    const value = Number(columnWidthDraft);
    if (!Number.isFinite(value)) {
      workbookStore.setStatus("Invalid column width");
      return;
    }
    workbookStore.setActiveColumnWidth(value);
  }

  function applyFilter() {
    workbookStore.filterActiveColumn(filterDraft);
  }

  function openFormatDialog() {
    setNumberFormatDraft(presetForNumberFormat(snapshot.activeCellStyle?.numberFormat));
    setFormatDialogOpen(true);
  }

  function applyCellFormat() {
    workbookStore.applyActiveCellNumberFormat(numberFormatDraft);
    setFormatDialogOpen(false);
  }

  function openDataValidationDialog() {
    const activeValidation = snapshot.activeDataValidation;
    setValidationTypeDraft(activeValidation?.type ?? "list");
    setValidationListDraft(activeValidation?.type === "list" ? activeValidation.values.join(", ") : "Open,Closed");
    setValidationMinimumDraft(activeValidation?.type === "decimal" || activeValidation?.type === "whole" ? String(activeValidation.minimum) : "0");
    setValidationMaximumDraft(activeValidation?.type === "decimal" || activeValidation?.type === "whole" ? String(activeValidation.maximum) : "1");
    setValidationDialogOpen(true);
  }

  function applyDataValidation() {
    if (validationTypeDraft === "list") {
      workbookStore.setActiveCellListValidation(validationListDraft.split(","));
    } else {
      workbookStore.setActiveCellNumberBetweenValidation(validationTypeDraft, Number(validationMinimumDraft), Number(validationMaximumDraft));
    }
    setValidationDialogOpen(false);
  }

  function clearDataValidation() {
    workbookStore.clearActiveCellDataValidation();
    setValidationDialogOpen(false);
  }

  function openConditionalFormattingDialog() {
    setConditionalThresholdDraft(snapshot.activeConditionalFormat?.formula ?? "1000");
    setConditionalDialogOpen(true);
  }

  function applyConditionalFormatting() {
    const threshold = Number(conditionalThresholdDraft);
    if (!Number.isFinite(threshold)) {
      workbookStore.setStatus("Conditional formatting threshold is invalid");
      return;
    }
    workbookStore.setActiveCellGreaterThanConditionalFormat(threshold);
    setConditionalDialogOpen(false);
  }

  function clearConditionalFormatting() {
    workbookStore.clearActiveCellConditionalFormatting();
    setConditionalDialogOpen(false);
  }

  const searchPosition = snapshot.search.count > 0 ? `${snapshot.search.activeIndex + 1} of ${snapshot.search.count}` : "0 matches";
  const activeRibbonLabel = RIBBON_TABS.find((tab) => tab.key === ribbonTab)?.label ?? "Home";
  const selectedNumberFormat = numberFormatPresets.find((preset) => preset.id === numberFormatDraft) ?? numberFormatPresets[0];

  function ribbonGroup(label: string, children: ReactNode) {
    return (
      <section className={styles.ribbonGroup} aria-label={`${label} group`} key={label}>
        <div className={styles.ribbonGroupBody}>{children}</div>
        <div className={styles.ribbonGroupLabel}>{label}</div>
      </section>
    );
  }

  function renderRibbonPanel() {
    switch (ribbonTab) {
      case "file":
        return (
          <>
            {ribbonGroup(
              "Workbook",
              <>
                <Button className={styles.ribbonLargeButton} appearance="subtle" icon={<FolderOpenRegular />} onClick={() => dispatchCommand("file.open")} aria-label="Open workbook">
                  Open
                </Button>
                <div className={styles.ribbonStack}>
                  <Button size="small" appearance="subtle" icon={<SaveRegular />} onClick={() => dispatchCommand("file.save")} aria-label="Save workbook">
                    Save
                  </Button>
                  <Button size="small" appearance="subtle" icon={<SaveCopyRegular />} onClick={() => dispatchCommand("file.saveAs")} aria-label="Save as">
                    Save as
                  </Button>
                </div>
              </>,
            )}
            {ribbonGroup(
              "Export",
              <>
                <Button size="small" appearance="subtle" icon={<ArrowDownloadRegular />} onClick={() => dispatchCommand("file.exportCsv")}>
                  CSV
                </Button>
                <Button size="small" appearance="subtle" icon={<ArrowDownloadRegular />} onClick={() => dispatchCommand("file.exportTsv")}>
                  TSV
                </Button>
              </>,
            )}
          </>
        );
      case "insert":
        return (
          <>
            {ribbonGroup(
              "Tables",
              <>
                <Button className={styles.ribbonLargeButton} appearance="subtle" icon={<TableRegular />} onClick={() => workbookStore.selectAllCells()}>
                  Select all
                </Button>
                <Button size="small" appearance="subtle" icon={<DocumentTableRegular />} onClick={() => workbookStore.insertActiveRow()}>
                  Insert row
                </Button>
                <Button size="small" appearance="subtle" icon={<DocumentTableRegular />} onClick={() => workbookStore.insertActiveColumn()}>
                  Insert column
                </Button>
              </>,
            )}
            {ribbonGroup(
              "Notes",
              <Button className={styles.ribbonLargeButton} appearance="subtle" icon={<CommentRegular />} onClick={saveComment}>
                Add note
              </Button>,
            )}
          </>
        );
      case "pageLayout":
        return (
          <>
            {ribbonGroup(
              "Page Setup",
              <div className={styles.ribbonFields}>
                <Select
                  size="small"
                  aria-label="Page orientation"
                  value={snapshot.pageSetup.orientation}
                  onChange={(event) => workbookStore.setActiveSheetPageOrientation(event.currentTarget.value as "portrait" | "landscape")}
                >
                  <option value="portrait">Portrait</option>
                  <option value="landscape">Landscape</option>
                </Select>
                <Select
                  size="small"
                  aria-label="Paper size"
                  value={snapshot.pageSetup.paperSize}
                  onChange={(event) => workbookStore.setActiveSheetPaperSize(event.currentTarget.value as "letter" | "a4")}
                >
                  <option value="letter">Letter</option>
                  <option value="a4">A4</option>
                </Select>
                <Select
                  size="small"
                  aria-label="Page margins"
                  value={snapshot.pageSetup.margins}
                  onChange={(event) => {
                    const value = event.currentTarget.value;
                    if (value === "normal" || value === "narrow" || value === "wide") {
                      workbookStore.setActiveSheetMarginsPreset(value);
                    }
                  }}
                >
                  <option value="normal">Normal margins</option>
                  <option value="narrow">Narrow margins</option>
                  <option value="wide">Wide margins</option>
                  <option value="custom" disabled>
                    Custom margins
                  </option>
                </Select>
              </div>,
            )}
            {ribbonGroup(
              "Sheet Options",
              <Button
                className={styles.ribbonLargeButton}
                appearance={snapshot.pageSetup.printGridLines ? "primary" : "subtle"}
                icon={<DocumentTableRegular />}
                onClick={() => workbookStore.setActiveSheetPrintGridLines(!snapshot.pageSetup.printGridLines)}
              >
                Print gridlines
              </Button>,
            )}
            {ribbonGroup(
              "Cell Size",
              <div className={styles.ribbonFields}>
                <Input
                  size="small"
                  value={columnWidthDraft}
                  aria-label="Ribbon column width"
                  inputMode="numeric"
                  onChange={(_, data) => setColumnWidthDraft(data.value)}
                />
                <Button size="small" appearance="subtle" onClick={applyColumnWidth}>
                  Apply column
                </Button>
                <Input size="small" value={rowHeightDraft} aria-label="Ribbon row height" inputMode="numeric" onChange={(_, data) => setRowHeightDraft(data.value)} />
                <Button size="small" appearance="subtle" onClick={applyRowHeight}>
                  Apply row
                </Button>
              </div>,
            )}
            {ribbonGroup(
              "Visibility",
              <div className={styles.ribbonStack}>
                <Button size="small" appearance="subtle" onClick={() => workbookStore.hideActiveColumn()}>
                  Hide column
                </Button>
                <Button size="small" appearance="subtle" onClick={() => workbookStore.hideActiveRow()}>
                  Hide row
                </Button>
                <Button size="small" appearance="subtle" onClick={() => workbookStore.unhideAllRowsAndColumns()}>
                  Unhide all
                </Button>
              </div>,
            )}
          </>
        );
      case "formulas":
        return (
          <>
            {ribbonGroup(
              "Function Library",
              <>
                <Button className={styles.ribbonLargeButton} appearance="subtle" icon={<CalculatorRegular />} onClick={() => workbookStore.setActiveRaw("=SUM(A2:A4)")}>
                  AutoSum
                </Button>
                <Button size="small" appearance="subtle" icon={<TextNumberFormatRegular />} onClick={submitFormula}>
                  Enter formula
                </Button>
              </>,
            )}
            {ribbonGroup(
              "Calculation",
              <>
                <Button className={styles.ribbonLargeButton} appearance="subtle" icon={<CalculatorRegular />} onClick={() => dispatchCommand("calc.recalculate")}>
                  Calculate
                </Button>
                <div className={styles.ribbonFields}>
                  <Select
                    size="small"
                    aria-label="Calculation mode"
                    value={snapshot.calculation.mode}
                    onChange={(event) =>
                      workbookStore.setCalculationMode(event.currentTarget.value as typeof snapshot.calculation.mode)
                    }
                  >
                    <option value="automatic">Automatic</option>
                    <option value="manual">Manual</option>
                  </Select>
                  <div className={styles.searchSummary}>
                    {snapshot.diagnostics.dirtyCells.toLocaleString()} dirty cells
                  </div>
                </div>
              </>,
            )}
          </>
        );
      case "data":
        return (
          <>
            {ribbonGroup(
              "Sort & Filter",
              <>
                <Button className={styles.ribbonLargeButton} appearance="subtle" icon={<FilterRegular />} onClick={applyFilter}>
                  Apply filter
                </Button>
                <div className={styles.ribbonFields}>
                  <Input
                    size="small"
                    value={filterDraft}
                    aria-label="Ribbon filter text"
                    placeholder="Filter active column"
                    onChange={(_, data) => setFilterDraft(data.value)}
                  />
                  <div className={styles.buttonRow}>
                    <Button size="small" appearance="subtle" icon={<ArrowSortRegular />} onClick={() => workbookStore.sortActiveColumn("asc")}>
                      Sort ascending
                    </Button>
                    <Button size="small" appearance="subtle" icon={<ArrowSortRegular />} onClick={() => workbookStore.sortActiveColumn("desc")}>
                      Sort descending
                    </Button>
                  </div>
                  <Button size="small" appearance="subtle" onClick={() => workbookStore.clearActiveFilter()}>
                    Clear filter
                  </Button>
                </div>
              </>,
            )}
            {ribbonGroup(
              "Data Tools",
              <Button className={styles.ribbonLargeButton} appearance="subtle" icon={<TableRegular />} onClick={openDataValidationDialog}>
                Data validation
              </Button>,
            )}
          </>
        );
      case "review":
        return (
          <>
            {ribbonGroup(
              "Comments",
              <>
                <Button className={styles.ribbonLargeButton} appearance="subtle" icon={<CommentRegular />} onClick={saveComment}>
                  Save note
                </Button>
                <Button size="small" appearance="subtle" onClick={() => workbookStore.clearActiveComment()}>
                  Clear note
                </Button>
              </>,
            )}
            {ribbonGroup(
              "Protection",
              <div className={styles.ribbonStack}>
                <Button size="small" appearance="subtle" onClick={() => workbookStore.protectActiveSheet()} disabled={snapshot.activeSheetProtected}>
                  Protect sheet
                </Button>
                <Button size="small" appearance="subtle" onClick={() => workbookStore.unprotectActiveSheet()} disabled={!snapshot.activeSheetProtected}>
                  Unprotect sheet
                </Button>
              </div>,
            )}
            {ribbonGroup(
              "Editing",
              <div className={styles.ribbonStack}>
                <Button size="small" appearance="subtle" icon={<SearchRegular />} onClick={findCells}>
                  Find
                </Button>
                <Button size="small" appearance="subtle" onClick={replaceCurrent} disabled={snapshot.search.count === 0}>
                  Replace
                </Button>
                <Button size="small" appearance="subtle" onClick={replaceAll}>
                  Replace all
                </Button>
              </div>,
            )}
          </>
        );
      case "view":
        return (
          <>
            {ribbonGroup(
              "Workbook Views",
              <Button className={styles.ribbonLargeButton} appearance="subtle" icon={<WindowRegular />} onClick={() => workbookStore.setStatus("Normal view")}>
                Normal
              </Button>,
            )}
            {ribbonGroup(
              "Zoom",
              <>
                <Button size="small" appearance="subtle" icon={<ZoomOutRegular />} onClick={() => dispatchCommand("view.zoomOut")} aria-label="Zoom out">
                  Out
                </Button>
                <Button size="small" appearance="subtle" icon={<ZoomInRegular />} onClick={() => dispatchCommand("view.zoomIn")} aria-label="Zoom in">
                  In
                </Button>
              </>,
            )}
            {ribbonGroup(
              "Window",
              <div className={styles.ribbonStack}>
                <Button size="small" appearance="subtle" icon={<WindowTextRegular />} onClick={() => workbookStore.freezePanesAtSelection()}>
                  Freeze panes
                </Button>
                <Button size="small" appearance="subtle" onClick={() => workbookStore.freezeTopRow()}>
                  Freeze top row
                </Button>
                <Button size="small" appearance="subtle" onClick={() => workbookStore.freezeFirstColumn()}>
                  Freeze first column
                </Button>
                <Button size="small" appearance="subtle" onClick={() => workbookStore.unfreezePanes()}>
                  Unfreeze panes
                </Button>
              </div>,
            )}
          </>
        );
      case "developer":
        return (
          <>
            {ribbonGroup(
              "Code",
              <>
                <Button className={styles.ribbonLargeButton} appearance="subtle" icon={<PlayRegular />} onClick={() => dispatchCommand("macro.runSample", commandContext)} aria-label="Run sample macro">
                  Run macro
                </Button>
                <Button size="small" appearance="subtle" icon={<CodeRegular />} onClick={() => workbookStore.setStatus("Macros run in a sandboxed worker")}>
                  Macro security
                </Button>
              </>,
            )}
            {ribbonGroup(
              "Controls",
              <Button className={styles.ribbonLargeButton} appearance="subtle" icon={<DeveloperBoardSearchRegular />} onClick={() => dispatchCommand("font.queryLocal", commandContext)} aria-label="Query local fonts">
                Local fonts
              </Button>,
            )}
          </>
        );
      case "home":
      default:
        return (
          <>
            {ribbonGroup(
              "Clipboard",
              <>
                <Button className={styles.ribbonLargeButton} appearance="subtle" icon={<ClipboardPasteRegular />} onClick={pasteClipboard}>
                  Paste
                </Button>
                <div className={styles.ribbonStack}>
                  <Button size="small" appearance="subtle" icon={<CutRegular />} onClick={cutSelection}>
                    Cut
                  </Button>
                  <Button size="small" appearance="subtle" icon={<CopyRegular />} onClick={copySelection}>
                    Copy
                  </Button>
                </div>
              </>,
            )}
            {ribbonGroup(
              "Font",
              <Button className={styles.ribbonLargeButton} appearance="subtle" icon={<TextFontRegular />} onClick={() => dispatchCommand("font.queryLocal", commandContext)} aria-label="Query local fonts">
                Fonts
              </Button>,
            )}
            {ribbonGroup(
              "Number",
              <Button className={styles.ribbonLargeButton} appearance="subtle" icon={<TextNumberFormatRegular />} onClick={openFormatDialog}>
                Format cells
              </Button>,
            )}
            {ribbonGroup(
              "Alignment",
              <div className={styles.ribbonStack}>
                <div className={styles.buttonRow}>
                  <Tooltip content="Align left" relationship="label">
                    <Button
                      size="small"
                      appearance="subtle"
                      icon={<TextAlignLeftRegular />}
                      aria-label="Align left"
                      onClick={() => workbookStore.applyActiveCellAlignment({ horizontal: "left" })}
                    />
                  </Tooltip>
                  <Tooltip content="Center" relationship="label">
                    <Button
                      size="small"
                      appearance="subtle"
                      icon={<TextAlignCenterRegular />}
                      aria-label="Center align"
                      onClick={() => workbookStore.applyActiveCellAlignment({ horizontal: "center" })}
                    />
                  </Tooltip>
                  <Tooltip content="Align right" relationship="label">
                    <Button
                      size="small"
                      appearance="subtle"
                      icon={<TextAlignRightRegular />}
                      aria-label="Align right"
                      onClick={() => workbookStore.applyActiveCellAlignment({ horizontal: "right" })}
                    />
                  </Tooltip>
                </div>
                <div className={styles.buttonRow}>
                  <Button size="small" appearance="subtle" icon={<SquareTextArrowRepeatAllRegular />} onClick={() => workbookStore.toggleActiveCellWrapText()}>
                    Wrap text
                  </Button>
                  <Button size="small" appearance="subtle" icon={<TableCellsMergeRegular />} onClick={() => workbookStore.mergeSelectionCenter()}>
                    Merge & Center
                  </Button>
                  <Button size="small" appearance="subtle" onClick={() => workbookStore.unmergeActiveCell()}>
                    Unmerge
                  </Button>
                </div>
              </div>,
            )}
            {ribbonGroup(
              "Styles",
              <Button className={styles.ribbonLargeButton} appearance="subtle" icon={<TextNumberFormatRegular />} onClick={openConditionalFormattingDialog}>
                Conditional formatting
              </Button>,
            )}
            {ribbonGroup(
              "Cells",
              <div className={styles.ribbonStack}>
                <Button size="small" appearance="subtle" onClick={() => workbookStore.insertActiveRow()}>
                  Insert row
                </Button>
                <Button size="small" appearance="subtle" onClick={() => workbookStore.deleteActiveRow()}>
                  Delete row
                </Button>
                <Button size="small" appearance="subtle" onClick={() => workbookStore.insertActiveColumn()}>
                  Insert column
                </Button>
                <Button size="small" appearance="subtle" onClick={() => workbookStore.deleteActiveColumn()}>
                  Delete column
                </Button>
              </div>,
            )}
            {ribbonGroup(
              "Editing",
              <div className={styles.ribbonFields}>
                <Input size="small" value={findDraft} aria-label="Ribbon find text" placeholder="Find" onChange={(_, data) => setFindDraft(data.value)} />
                <div className={styles.buttonRow}>
                  <Button size="small" appearance="subtle" icon={<SearchRegular />} onClick={findCells}>
                    Find
                  </Button>
                  <Button size="small" appearance="subtle" onClick={() => findNext(1)} disabled={snapshot.search.count === 0}>
                    Next
                  </Button>
                </div>
                <Input size="small" value={jumpDraft} aria-label="Ribbon go to cell" placeholder="A1" onChange={(_, data) => setJumpDraft(data.value)} />
                <Button size="small" appearance="subtle" onClick={jumpToCell}>
                  Go
                </Button>
              </div>,
            )}
          </>
        );
    }
  }

  return (
    <FluentProvider theme={dark ? webDarkTheme : webLightTheme}>
      <div className={styles.app}>
        <header className={styles.titleBar}>
          <div className={styles.brand}>
            <div className={styles.workbookName}>{snapshot.workbookName}</div>
            <div className={styles.fileName}>{snapshot.fileHandleName ?? "Local workbook"}</div>
          </div>
          <div className={styles.quickAccess}>
            <Toolbar aria-label="Quick access toolbar" size="small">
              <Tooltip content="Open workbook" relationship="label">
                <ToolbarButton aria-label="Open workbook" icon={<FolderOpenRegular />} onClick={() => dispatchCommand("file.open")} />
              </Tooltip>
              <Tooltip content="Save workbook" relationship="label">
                <ToolbarButton aria-label="Save workbook" icon={<SaveRegular />} onClick={() => dispatchCommand("file.save")} />
              </Tooltip>
              <Tooltip content={snapshot.history.undoLabel ? `Undo ${snapshot.history.undoLabel}` : "Undo"} relationship="label">
                <ToolbarButton aria-label="Undo" icon={<ArrowUndoRegular />} disabled={!snapshot.history.canUndo} onClick={() => dispatchCommand("edit.undo")} />
              </Tooltip>
              <Tooltip content={snapshot.history.redoLabel ? `Redo ${snapshot.history.redoLabel}` : "Redo"} relationship="label">
                <ToolbarButton aria-label="Redo" icon={<ArrowRedoRegular />} disabled={!snapshot.history.canRedo} onClick={() => dispatchCommand("edit.redo")} />
              </Tooltip>
            </Toolbar>
          </div>
          <Button size="small" appearance="subtle" onClick={() => setDark((value) => !value)}>
            {dark ? "Light" : "Dark"}
          </Button>
        </header>

        <section className={styles.ribbon} aria-label="Excel ribbon">
          <div className={styles.ribbonTabs}>
            <TabList
              size="small"
              selectedValue={ribbonTab}
              aria-label="Ribbon tabs"
              onTabSelect={(_, data) => setRibbonTab(data.value as RibbonTabKey)}
            >
              {RIBBON_TABS.map((tab) => (
                <Tab key={tab.key} value={tab.key}>
                  {tab.label}
                </Tab>
              ))}
            </TabList>
          </div>
          <div className={styles.ribbonPanel} role="tabpanel" aria-label={`${activeRibbonLabel} ribbon commands`}>
            {renderRibbonPanel()}
          </div>
        </section>

        <section className={styles.formulaBarRow} aria-label="Formula entry">
          <div className={styles.formulaBar}>
            <Input className={styles.nameBox} value={toA1(snapshot.selection.active)} readOnly aria-label="Name box" />
            <span className={styles.formulaGlyph} aria-hidden="true">
              fx
            </span>
            <Input
              value={formulaDraft}
              aria-label="Formula bar"
              onChange={(_, data) => setFormulaDraft(data.value)}
              onKeyDown={(event) => {
                if (event.key === "Enter") {
                  submitFormula();
                }
                if (event.key === "Escape") {
                  setFormulaDraft(snapshot.formulaText);
                }
              }}
            />
            <Button size="small" onClick={submitFormula}>
              Enter
            </Button>
          </div>
        </section>

        <main className={styles.workspace}>
          <SpreadsheetViewport snapshot={snapshot} />
          <aside className={styles.sidePanel} aria-label="Workbook diagnostics">
            <section className={styles.panelSection}>
              <div className={styles.panelTitle}>Model</div>
              <div className={styles.metricGrid}>
                <span>Logical rows</span>
                <strong>{snapshot.maxRows.toLocaleString()}</strong>
                <span>Logical columns</span>
                <strong>{snapshot.maxCols.toLocaleString()}</strong>
                <span>Materialized cells</span>
                <strong>{snapshot.diagnostics.materializedCells.toLocaleString()}</strong>
                <span>Dependency edges</span>
                <strong>{snapshot.diagnostics.dependencyEdges.toLocaleString()}</strong>
                <span>Comments</span>
                <strong>{snapshot.diagnostics.comments.toLocaleString()}</strong>
                <span>Undo</span>
                <strong>{snapshot.history.undoLabel ?? "None"}</strong>
                <span>Redo</span>
                <strong>{snapshot.history.redoLabel ?? "None"}</strong>
              </div>
            </section>
            <section className={styles.panelSection}>
              <div className={styles.panelTitle}>Comment</div>
              <div className={styles.diagnostics}>
                <Textarea
                  value={commentDraft}
                  aria-label="Active cell comment"
                  resize="vertical"
                  onChange={(_, data) => setCommentDraft(data.value)}
                />
                <div style={{ display: "flex", gap: 8 }}>
                  <Button size="small" onClick={saveComment}>
                    Save
                  </Button>
                  <Button size="small" appearance="subtle" onClick={() => workbookStore.clearActiveComment()}>
                    Clear
                  </Button>
                </div>
              </div>
            </section>
            <section className={styles.panelSection}>
              <div className={styles.panelTitle}>Find</div>
              <div className={styles.diagnostics}>
                <Input
                  value={findDraft}
                  aria-label="Find text"
                  placeholder="Find"
                  onChange={(_, data) => setFindDraft(data.value)}
                  onKeyDown={(event) => {
                    if (event.key === "Enter") {
                      findCells();
                    }
                  }}
                />
                <div className={styles.buttonRow}>
                  <Button size="small" onClick={findCells}>
                    Find
                  </Button>
                  <Button size="small" appearance="subtle" onClick={() => findNext(-1)} disabled={snapshot.search.count === 0}>
                    Previous
                  </Button>
                  <Button size="small" appearance="subtle" onClick={() => findNext(1)} disabled={snapshot.search.count === 0}>
                    Next
                  </Button>
                </div>
                <Input
                  value={replaceDraft}
                  aria-label="Replace with"
                  placeholder="Replace"
                  onChange={(_, data) => setReplaceDraft(data.value)}
                  onKeyDown={(event) => {
                    if (event.key === "Enter") {
                      replaceCurrent();
                    }
                  }}
                />
                <div className={styles.buttonRow}>
                  <Button size="small" onClick={replaceCurrent} disabled={snapshot.search.count === 0}>
                    Replace
                  </Button>
                  <Button size="small" appearance="subtle" onClick={replaceAll}>
                    Replace all
                  </Button>
                </div>
                <div className={styles.searchSummary} aria-live="polite">
                  {searchPosition}
                </div>
                <Input
                  value={jumpDraft}
                  aria-label="Go to cell"
                  placeholder="A1"
                  onChange={(_, data) => setJumpDraft(data.value)}
                  onKeyDown={(event) => {
                    if (event.key === "Enter") {
                      jumpToCell();
                    }
                  }}
                />
                <div className={styles.buttonRow}>
                  <Button size="small" onClick={jumpToCell}>
                    Go
                  </Button>
                </div>
              </div>
            </section>
            <section className={styles.panelSection}>
              <div className={styles.panelTitle}>Layout</div>
              <div className={styles.diagnostics}>
                <Input
                  value={columnWidthDraft}
                  aria-label="Column width"
                  inputMode="numeric"
                  onChange={(_, data) => setColumnWidthDraft(data.value)}
                  onKeyDown={(event) => {
                    if (event.key === "Enter") {
                      applyColumnWidth();
                    }
                  }}
                />
                <div className={styles.buttonRow}>
                  <Button size="small" onClick={applyColumnWidth}>
                    Apply column
                  </Button>
                  <Button size="small" appearance="subtle" onClick={() => workbookStore.insertActiveColumn()}>
                    Insert column
                  </Button>
                  <Button size="small" appearance="subtle" onClick={() => workbookStore.deleteActiveColumn()}>
                    Delete column
                  </Button>
                  <Button size="small" appearance="subtle" onClick={() => workbookStore.hideActiveColumn()}>
                    Hide column
                  </Button>
                </div>
                <Input
                  value={rowHeightDraft}
                  aria-label="Row height"
                  inputMode="numeric"
                  onChange={(_, data) => setRowHeightDraft(data.value)}
                  onKeyDown={(event) => {
                    if (event.key === "Enter") {
                      applyRowHeight();
                    }
                  }}
                />
                <div className={styles.buttonRow}>
                  <Button size="small" onClick={applyRowHeight}>
                    Apply row
                  </Button>
                  <Button size="small" appearance="subtle" onClick={() => workbookStore.insertActiveRow()}>
                    Insert row
                  </Button>
                  <Button size="small" appearance="subtle" onClick={() => workbookStore.deleteActiveRow()}>
                    Delete row
                  </Button>
                  <Button size="small" appearance="subtle" onClick={() => workbookStore.hideActiveRow()}>
                    Hide row
                  </Button>
                  <Button size="small" appearance="subtle" onClick={() => workbookStore.unhideAllRowsAndColumns()}>
                    Unhide all
                  </Button>
                </div>
                <div className={styles.buttonRow}>
                  <Button size="small" onClick={() => workbookStore.freezePanesAtSelection()}>
                    Freeze panes
                  </Button>
                  <Button size="small" appearance="subtle" onClick={() => workbookStore.unfreezePanes()}>
                    Unfreeze panes
                  </Button>
                </div>
              </div>
            </section>
            <section className={styles.panelSection}>
              <div className={styles.panelTitle}>Data</div>
              <div className={styles.diagnostics}>
                <Input
                  value={filterDraft}
                  aria-label="Filter text"
                  placeholder="Filter active column"
                  onChange={(_, data) => setFilterDraft(data.value)}
                  onKeyDown={(event) => {
                    if (event.key === "Enter") {
                      applyFilter();
                    }
                  }}
                />
                <div className={styles.buttonRow}>
                  <Button size="small" onClick={applyFilter}>
                    Apply filter
                  </Button>
                  <Button size="small" appearance="subtle" onClick={() => workbookStore.clearActiveFilter()}>
                    Clear filter
                  </Button>
                </div>
                <div className={styles.buttonRow}>
                  <Button size="small" onClick={() => workbookStore.sortActiveColumn("asc")}>
                    Sort ascending
                  </Button>
                  <Button size="small" appearance="subtle" onClick={() => workbookStore.sortActiveColumn("desc")}>
                    Sort descending
                  </Button>
                </div>
              </div>
            </section>
            <section className={styles.panelSection}>
              <div className={styles.panelTitle}>Fonts</div>
              <div className={styles.diagnostics}>
                <div>{fontState?.message ?? "Permission has not been requested."}</div>
                {(fontState?.fonts ?? []).slice(0, 5).map((font) => (
                  <div className={styles.diagnostic} key={`${font.postscriptName}-${font.style}`}>
                    {font.family} {font.style}
                  </div>
                ))}
              </div>
            </section>
            <section className={styles.panelSection}>
              <div className={styles.panelTitle}>Macro</div>
              <div className={styles.diagnostics}>
                {macroDiagnostics.length === 0 ? (
                  <div>No macro diagnostics.</div>
                ) : (
                  macroDiagnostics.map((diagnostic, index) => (
                    <div className={styles.diagnostic} key={`${diagnostic.level}-${index}`}>
                      {diagnostic.level}: {diagnostic.message}
                    </div>
                  ))
                )}
              </div>
            </section>
          </aside>
        </main>

        <Dialog open={formatDialogOpen} onOpenChange={(_, data) => setFormatDialogOpen(data.open)}>
          <DialogSurface aria-label="Format Cells dialog">
            <DialogBody>
              <DialogTitle>Format Cells</DialogTitle>
              <DialogContent className={styles.formatDialogContent}>
                <div className={styles.formatSummary}>
                  <span>Cell</span>
                  <strong>{toA1(snapshot.selection.active)}</strong>
                  <span>Current</span>
                  <strong>{snapshot.activeCellStyle?.numberFormat ?? "General"}</strong>
                  <span>Preview</span>
                  <strong>{selectedNumberFormat.displayCode}</strong>
                </div>
                <Field label="Number format">
                  <Select
                    aria-label="Number format"
                    value={numberFormatDraft}
                    onChange={(event) => setNumberFormatDraft(event.currentTarget.value as NumberFormatPreset)}
                  >
                    {numberFormatPresets.map((preset) => (
                      <option key={preset.id} value={preset.id}>
                        {preset.label}
                      </option>
                    ))}
                  </Select>
                </Field>
              </DialogContent>
              <DialogActions>
                <Button appearance="primary" onClick={applyCellFormat}>
                  Apply
                </Button>
                <Button appearance="secondary" onClick={() => setFormatDialogOpen(false)}>
                  Cancel
                </Button>
              </DialogActions>
            </DialogBody>
          </DialogSurface>
        </Dialog>

        <Dialog open={validationDialogOpen} onOpenChange={(_, data) => setValidationDialogOpen(data.open)}>
          <DialogSurface aria-label="Data Validation dialog">
            <DialogBody>
              <DialogTitle>Data Validation</DialogTitle>
              <DialogContent className={styles.formatDialogContent}>
                <div className={styles.formatSummary}>
                  <span>Cell</span>
                  <strong>{toA1(snapshot.selection.active)}</strong>
                  <span>Type</span>
                  <strong>{snapshot.activeDataValidation?.type ?? "None"}</strong>
                  <span>Rule</span>
                  <strong>
                    {snapshot.activeDataValidation?.type === "list"
                      ? snapshot.activeDataValidation.values.join(", ")
                      : snapshot.activeDataValidation?.type === "decimal" || snapshot.activeDataValidation?.type === "whole"
                        ? `${snapshot.activeDataValidation.minimum} to ${snapshot.activeDataValidation.maximum}`
                        : "None"}
                  </strong>
                </div>
                <Field label="Allow">
                  <Select
                    aria-label="Validation type"
                    value={validationTypeDraft}
                    onChange={(event) => setValidationTypeDraft(event.currentTarget.value as "list" | "decimal" | "whole")}
                  >
                    <option value="list">List</option>
                    <option value="decimal">Decimal</option>
                    <option value="whole">Whole number</option>
                  </Select>
                </Field>
                {validationTypeDraft === "list" ? (
                  <Field label="List values">
                    <Input
                      aria-label="Validation list values"
                      value={validationListDraft}
                      onChange={(_, data) => setValidationListDraft(data.value)}
                    />
                  </Field>
                ) : (
                  <>
                    <Field label="Minimum">
                      <Input
                        aria-label="Validation minimum"
                        inputMode="decimal"
                        value={validationMinimumDraft}
                        onChange={(_, data) => setValidationMinimumDraft(data.value)}
                      />
                    </Field>
                    <Field label="Maximum">
                      <Input
                        aria-label="Validation maximum"
                        inputMode="decimal"
                        value={validationMaximumDraft}
                        onChange={(_, data) => setValidationMaximumDraft(data.value)}
                      />
                    </Field>
                  </>
                )}
              </DialogContent>
              <DialogActions>
                <Button appearance="primary" onClick={applyDataValidation}>
                  Apply validation
                </Button>
                <Button appearance="secondary" onClick={clearDataValidation}>
                  Clear validation
                </Button>
                <Button appearance="subtle" onClick={() => setValidationDialogOpen(false)}>
                  Cancel
                </Button>
              </DialogActions>
            </DialogBody>
          </DialogSurface>
        </Dialog>

        <Dialog open={conditionalDialogOpen} onOpenChange={(_, data) => setConditionalDialogOpen(data.open)}>
          <DialogSurface aria-label="Conditional Formatting dialog">
            <DialogBody>
              <DialogTitle>Conditional Formatting</DialogTitle>
              <DialogContent className={styles.formatDialogContent}>
                <div className={styles.formatSummary}>
                  <span>Cell</span>
                  <strong>{toA1(snapshot.selection.active)}</strong>
                  <span>Rule</span>
                  <strong>{snapshot.activeConditionalFormat ? "Greater than" : "None"}</strong>
                  <span>Threshold</span>
                  <strong>{snapshot.activeConditionalFormat?.formula ?? "None"}</strong>
                </div>
                <Field label="Greater than">
                  <Input
                    aria-label="Conditional greater than value"
                    inputMode="decimal"
                    value={conditionalThresholdDraft}
                    onChange={(_, data) => setConditionalThresholdDraft(data.value)}
                  />
                </Field>
              </DialogContent>
              <DialogActions>
                <Button appearance="primary" onClick={applyConditionalFormatting}>
                  Apply conditional formatting
                </Button>
                <Button appearance="secondary" onClick={clearConditionalFormatting}>
                  Clear conditional formatting
                </Button>
                <Button appearance="subtle" onClick={() => setConditionalDialogOpen(false)}>
                  Cancel
                </Button>
              </DialogActions>
            </DialogBody>
          </DialogSurface>
        </Dialog>

        <footer className={styles.statusBar}>
          <span>{snapshot.statusText}</span>
          <span>{snapshot.activeSheetName}</span>
          <span>{Math.round(snapshot.viewport.zoom * 100)}%</span>
        </footer>
      </div>
    </FluentProvider>
  );
}
