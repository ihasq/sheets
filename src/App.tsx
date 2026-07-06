import {
  Button,
  FluentProvider,
  Input,
  Menu,
  MenuItem,
  MenuList,
  MenuPopover,
  MenuTrigger,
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
  ArrowUndoRegular,
  CalculatorRegular,
  FolderOpenRegular,
  PlayRegular,
  SaveCopyRegular,
  SaveRegular,
  TextFontRegular,
  ZoomInRegular,
  ZoomOutRegular,
} from "@fluentui/react-icons";
import { useCallback, useEffect, useMemo, useState } from "react";
import { dispatchCommand } from "./commands/commandBus";
import { connectWorkbookAutosave } from "./file/autoSave";
import type { LocalFontState } from "./fonts/localFonts";
import { runMacro } from "./macro/macroHost";
import type { MacroDiagnostic, MacroManifest } from "./macro/types";
import { toA1 } from "./model/addresses";
import { workbookStore } from "./store/workbookStore";
import { useWorkbookSnapshot } from "./store/useWorkbookSnapshot";
import { SpreadsheetViewport } from "./ui/SpreadsheetViewport";

const useStyles = makeStyles({
  app: {
    height: "100vh",
    display: "grid",
    gridTemplateRows: "auto auto 1fr auto",
    backgroundColor: tokens.colorNeutralBackground2,
    color: tokens.colorNeutralForeground1,
  },
  titleBar: {
    minHeight: "44px",
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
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
  ribbon: {
    display: "grid",
    gridTemplateColumns: "auto 1fr auto",
    gap: "12px",
    alignItems: "center",
    padding: "6px 10px",
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  formulaBar: {
    display: "grid",
    gridTemplateColumns: "96px minmax(160px, 1fr) auto",
    gap: "8px",
    alignItems: "center",
    minWidth: 0,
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
  const [formulaDraft, setFormulaDraft] = useState(snapshot.formulaText);
  const [commentDraft, setCommentDraft] = useState(snapshot.activeComment?.text ?? "");
  const [fontState, setFontState] = useState<LocalFontState | null>(null);
  const [macroDiagnostics, setMacroDiagnostics] = useState<MacroDiagnostic[]>([]);

  useEffect(() => connectWorkbookAutosave(workbookStore), []);

  useEffect(() => {
    setFormulaDraft(snapshot.formulaText);
  }, [snapshot.formulaText]);

  useEffect(() => {
    setCommentDraft(snapshot.activeComment?.text ?? "");
  }, [snapshot.activeComment?.id, snapshot.activeComment?.text, snapshot.selection.active]);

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
  }

  function saveComment() {
    workbookStore.setActiveComment(commentDraft);
  }

  return (
    <FluentProvider theme={dark ? webDarkTheme : webLightTheme}>
      <div className={styles.app}>
        <header className={styles.titleBar}>
          <div className={styles.brand}>
            <div className={styles.workbookName}>{snapshot.workbookName}</div>
            <div className={styles.fileName}>{snapshot.fileHandleName ?? "Local workbook"}</div>
          </div>
          <Button size="small" appearance="subtle" onClick={() => setDark((value) => !value)}>
            {dark ? "Light" : "Dark"}
          </Button>
        </header>

        <section className={styles.ribbon}>
          <Toolbar aria-label="Workbook commands" size="small">
            <Tooltip content="Open workbook" relationship="label">
              <ToolbarButton aria-label="Open workbook" icon={<FolderOpenRegular />} onClick={() => dispatchCommand("file.open")} />
            </Tooltip>
            <Tooltip content="Save workbook" relationship="label">
              <ToolbarButton aria-label="Save workbook" icon={<SaveRegular />} onClick={() => dispatchCommand("file.save")} />
            </Tooltip>
            <Tooltip content="Save as" relationship="label">
              <ToolbarButton aria-label="Save as" icon={<SaveCopyRegular />} onClick={() => dispatchCommand("file.saveAs")} />
            </Tooltip>
            <Menu>
              <MenuTrigger disableButtonEnhancement>
                <ToolbarButton aria-label="Export workbook" icon={<ArrowDownloadRegular />} />
              </MenuTrigger>
              <MenuPopover>
                <MenuList>
                  <MenuItem onClick={() => dispatchCommand("file.exportCsv")}>CSV</MenuItem>
                  <MenuItem onClick={() => dispatchCommand("file.exportTsv")}>TSV</MenuItem>
                </MenuList>
              </MenuPopover>
            </Menu>
            <Tooltip content={snapshot.history.undoLabel ? `Undo ${snapshot.history.undoLabel}` : "Undo"} relationship="label">
              <ToolbarButton aria-label="Undo" icon={<ArrowUndoRegular />} disabled={!snapshot.history.canUndo} onClick={() => dispatchCommand("edit.undo")} />
            </Tooltip>
            <Tooltip content={snapshot.history.redoLabel ? `Redo ${snapshot.history.redoLabel}` : "Redo"} relationship="label">
              <ToolbarButton aria-label="Redo" icon={<ArrowRedoRegular />} disabled={!snapshot.history.canRedo} onClick={() => dispatchCommand("edit.redo")} />
            </Tooltip>
            <Tooltip content="Recalculate" relationship="label">
              <ToolbarButton aria-label="Recalculate" icon={<CalculatorRegular />} onClick={() => dispatchCommand("calc.recalculate")} />
            </Tooltip>
            <Tooltip content="Query local fonts" relationship="label">
              <ToolbarButton aria-label="Query local fonts" icon={<TextFontRegular />} onClick={() => dispatchCommand("font.queryLocal", commandContext)} />
            </Tooltip>
            <Tooltip content="Run sample macro" relationship="label">
              <ToolbarButton aria-label="Run sample macro" icon={<PlayRegular />} onClick={() => dispatchCommand("macro.runSample", commandContext)} />
            </Tooltip>
            <Tooltip content="Zoom out" relationship="label">
              <ToolbarButton aria-label="Zoom out" icon={<ZoomOutRegular />} onClick={() => dispatchCommand("view.zoomOut")} />
            </Tooltip>
            <Tooltip content="Zoom in" relationship="label">
              <ToolbarButton aria-label="Zoom in" icon={<ZoomInRegular />} onClick={() => dispatchCommand("view.zoomIn")} />
            </Tooltip>
          </Toolbar>

          <div className={styles.formulaBar}>
            <Input className={styles.nameBox} value={toA1(snapshot.selection.active)} readOnly aria-label="Name box" />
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

          <TabList size="small" selectedValue="home">
            <Tab value="home">Home</Tab>
            <Tab value="data">Data</Tab>
            <Tab value="review">Review</Tab>
          </TabList>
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

        <footer className={styles.statusBar}>
          <span>{snapshot.statusText}</span>
          <span>{snapshot.activeSheetName}</span>
          <span>{Math.round(snapshot.viewport.zoom * 100)}%</span>
        </footer>
      </div>
    </FluentProvider>
  );
}
