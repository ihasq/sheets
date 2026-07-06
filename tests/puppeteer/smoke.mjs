import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { existsSync } from "node:fs";
import net from "node:net";
import { once } from "node:events";
import process from "node:process";
import JSZip from "jszip";
import puppeteer from "puppeteer";

const HOST = "127.0.0.1";
const CHROME_PATHS = [
  process.env.PUPPETEER_EXECUTABLE_PATH,
  process.platform === "darwin" ? "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome" : undefined,
  process.platform === "linux" ? "/usr/bin/google-chrome" : undefined,
  process.platform === "linux" ? "/usr/bin/chromium" : undefined,
  process.platform === "linux" ? "/usr/bin/chromium-browser" : undefined,
].filter(Boolean);
const headless = process.env.PUPPETEER_HEADLESS === "true";

const tests = [
  ["enforces the production content security policy", testContentSecurityPolicy],
  ["renders the SVG spreadsheet surface", testInitialRender],
  ["switches Excel-style ribbon tabs and runs ribbon commands", testExcelRibbonTabs],
  ["formats cells through the cell format dialog", testCellFormatDialog],
  ["wraps text and merges cells from the Home alignment ribbon", testAlignmentMergeControls],
  ["sets page layout print options and saves them to xlsx", testPageLayoutPrintSetup],
  ["uses manual calculation mode from the Formulas ribbon", testManualCalculationMode],
  ["applies conditional formatting from the Home ribbon", testConditionalFormattingDialog],
  ["enforces list data validation from the Data ribbon", testDataValidationDialog],
  ["enforces decimal data validation from the Data ribbon", testDecimalDataValidationDialog],
  ["protects sheets from the Review ribbon", testSheetProtectionControls],
  ["reports corrupt xlsx diagnostics without replacing the workbook", testCorruptXlsxOpen],
  ["keeps the SVG viewport visible while scrolling", testScrolledViewport],
  ["renders frozen panes instead of a detached crosshair", testFrozenPaneViewport],
  ["freezes and unfreezes panes from layout controls", testFreezePaneControls],
  ["freezes top row and first column from the View ribbon", testFreezeShortcutControls],
  ["finds replaces and jumps with SVG highlights", testFindReplaceGoTo],
  ["selects rows columns and all cells from SVG headers", testHeaderSelection],
  ["inserts and deletes active rows and columns", testInsertDeleteControls],
  ["opens a cell context menu for row and column commands", testCellContextMenu],
  ["opens row and column header context menus", testHeaderContextMenus],
  ["resizes hides and unhides rows and columns in SVG", testRowColumnLayoutControls],
  ["resizes row and column headers by dragging SVG handles", testHeaderDragResize],
  ["filters and sorts active columns in SVG", testFilterAndSortControls],
  ["opens a multi-sheet xlsx and switches sheet tabs", testOpenMultiSheetXlsx],
  ["renders SpreadsheetML cell styles in SVG", testStyledXlsxRendering],
  ["opens edits and saves xlsx to the existing file handle", testOpenEditSaveXlsx],
  ["falls back to save as when existing file permission is denied", testSaveAsAfterPermissionDenied],
  ["autosaves edits to IndexedDB without touching the source file", testAutosaveIndexedDb],
  ["queries local font metadata on demand", testLocalFontQuery],
  ["handles denied local font permission with fallbacks", testLocalFontDenied],
  ["edits formulas through the formula bar", testFormulaBarEditing],
  ["edits cells with keyboard input and undo/redo", testKeyboardEditUndoRedo],
  ["pastes a matrix and undoes it from the grid", testPasteUndo],
  ["updates comments and SVG indicators", testComments],
];

const delay = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

function findBrowserExecutable() {
  return CHROME_PATHS.find((candidate) => existsSync(candidate));
}

async function getAvailablePort() {
  const server = net.createServer();
  server.unref();
  await new Promise((resolve, reject) => {
    server.once("error", reject);
    server.listen(0, HOST, resolve);
  });
  const address = server.address();
  const port = typeof address === "object" && address ? address.port : 0;
  await new Promise((resolve, reject) => server.close((error) => (error ? reject(error) : resolve())));
  return port;
}

async function waitForServer(url, serverProcess, logs) {
  const deadline = Date.now() + 30_000;
  while (Date.now() < deadline) {
    if (serverProcess.exitCode !== null) {
      throw new Error(`Vite exited before becoming ready.\n${logs.join("")}`);
    }
    try {
      const response = await fetch(url);
      if (response.ok) {
        return;
      }
    } catch {
      // The server is still starting.
    }
    await delay(250);
  }
  throw new Error(`Timed out waiting for ${url}.\n${logs.join("")}`);
}

async function stopServer(serverProcess) {
  if (serverProcess.exitCode !== null) {
    return;
  }
  serverProcess.kill("SIGTERM");
  await Promise.race([
    once(serverProcess, "exit"),
    delay(2_000).then(() => {
      if (serverProcess.exitCode === null) {
        serverProcess.kill("SIGKILL");
      }
    }),
  ]);
}

async function openApp(page, url) {
  await page.goto(url, { waitUntil: "networkidle0" });
  await page.waitForSelector(".sheetSvg");
  await page.waitForFunction(() => {
    const svg = document.querySelector(".sheetSvg");
    return Boolean(svg && svg.clientWidth > 500 && svg.clientHeight > 300 && document.querySelectorAll(".cellText").length > 0);
  });
  await page.waitForFunction(() => {
    const scroller = document.querySelector(".sheetScroller");
    const svg = document.querySelector(".sheetSvg");
    const activeCell = document.querySelector(".activeCell");
    if (!scroller || !svg || !activeCell) {
      return false;
    }
    const scrollerRect = scroller.getBoundingClientRect();
    const svgRect = svg.getBoundingClientRect();
    const activeRect = activeCell.getBoundingClientRect();
    const hit = document.elementFromPoint(scrollerRect.left + 80, scrollerRect.top + 48);
    return (
      svgRect.top >= scrollerRect.top - 1 &&
      svgRect.top <= scrollerRect.top + 1 &&
      svgRect.left >= scrollerRect.left - 1 &&
      svgRect.left <= scrollerRect.left + 1 &&
      activeRect.top >= scrollerRect.top &&
      activeRect.left >= scrollerRect.left &&
      activeRect.bottom <= scrollerRect.bottom &&
      activeRect.right <= scrollerRect.right &&
      Boolean(hit?.closest(".sheetSvg"))
    );
  });
}

async function runCase(browser, url, name, fn) {
  const page = await browser.newPage();
  const pageErrors = [];
  page.on("pageerror", (error) => pageErrors.push(error.stack ?? error.message));
  try {
    await openApp(page, url);
    await fn(page);
    assert.deepEqual(pageErrors, [], `${name} emitted page errors`);
    process.stdout.write(`puppeteer ok: ${name}\n`);
  } finally {
    await page.close();
  }
}

async function cellTexts(page) {
  return page.evaluate(() => [...document.querySelectorAll(".cellText")].map((node) => node.textContent?.trim()).filter(Boolean));
}

async function waitForCellText(page, expected) {
  await page.waitForFunction(
    (text) => [...document.querySelectorAll(".cellText")].some((node) => node.textContent?.trim() === text),
    {},
    expected,
  );
}

async function formulaValue(page) {
  return page.$eval("input[aria-label='Formula bar']", (input) => input.value);
}

async function clickButtonByText(page, label) {
  await page.evaluate((text) => {
    const button = [...document.querySelectorAll("button")].find((candidate) => candidate.textContent?.trim() === text);
    if (!button) {
      throw new Error(`Button was not found: ${text}`);
    }
    button.click();
  }, label);
}

async function clickRibbonTab(page, label) {
  await page.evaluate((text) => {
    const tabLabel = (candidate) => {
      const value = candidate.textContent?.trim() ?? "";
      const midpoint = value.length / 2;
      return value.length % 2 === 0 && value.slice(0, midpoint) === value.slice(midpoint) ? value.slice(0, midpoint) : value;
    };
    const tab = [...document.querySelectorAll("[role='tab']")].find((candidate) => tabLabel(candidate) === text);
    if (!tab) {
      const labels = [...document.querySelectorAll("[role='tab']")]
        .map(tabLabel)
        .filter(Boolean);
      throw new Error(`Ribbon tab was not found: ${text}. Available tabs: ${labels.join(", ")}`);
    }
    tab.click();
  }, label);
  await page.waitForFunction(
    (text) => document.querySelector("[role='tabpanel']")?.getAttribute("aria-label") === `${text} ribbon commands`,
    {},
    label,
  );
}

async function clickMenuItemByText(page, label) {
  await page.evaluate((text) => {
    const item = [...document.querySelectorAll("[role='menu'] [role='menuitem']")].find((candidate) => candidate.textContent?.trim() === text);
    if (!item) {
      const labels = [...document.querySelectorAll("[role='menu'] [role='menuitem']")]
        .map((candidate) => candidate.textContent?.trim() ?? "")
        .filter(Boolean);
      throw new Error(`Menu item was not found: ${text}. Available menu items: ${labels.join(", ")}`);
    }
    item.click();
  }, label);
}

async function openContextMenuForActiveCell(page) {
  const point = await page.$eval(".activeCell", (cell) => {
    const rect = cell.getBoundingClientRect();
    return {
      x: rect.left + rect.width / 2,
      y: rect.top + rect.height / 2,
    };
  });
  await page.mouse.click(point.x, point.y, { button: "right" });
  await page.waitForSelector("[role='menu']");
}

async function openHeaderContextMenu(page, groupSelector, label) {
  const point = await page.evaluate(
    ({ groupSelector, label }) => {
      const group = [...document.querySelectorAll(groupSelector)].find((candidate) => candidate.querySelector("text")?.textContent?.trim() === label);
      if (!group) {
        throw new Error(`Header was not found: ${label}`);
      }
      const rect = group.getBoundingClientRect();
      return {
        x: rect.left + rect.width / 2,
        y: rect.top + rect.height / 2,
      };
    },
    { groupSelector, label },
  );
  await page.mouse.click(point.x, point.y, { button: "right" });
  await page.waitForSelector("[role='menu']");
}

async function clickButtonByLabel(page, label) {
  await page.evaluate((text) => {
    const button = [...document.querySelectorAll("button")].find(
      (candidate) => candidate.getAttribute("aria-label") === text || candidate.getAttribute("title") === text,
    );
    if (!button) {
      const labels = [...document.querySelectorAll("button")]
        .map((candidate) => candidate.getAttribute("aria-label") ?? candidate.getAttribute("title") ?? candidate.textContent?.trim() ?? "")
        .filter(Boolean);
      throw new Error(`Button was not found: ${text}. Available buttons: ${labels.join(", ")}`);
    }
    button.click();
  }, label);
}

async function submitFormula(page, value) {
  await fillInputByLabel(page, "Formula bar", value);
  await clickButtonByText(page, "Enter");
}

async function fillInputByLabel(page, label, value) {
  const selector = `input[aria-label='${label}']`;
  await page.waitForSelector(selector);
  await page.$eval(
    selector,
    (input, nextValue) => {
      input.focus();
      const descriptor = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, "value");
      descriptor?.set?.call(input, nextValue);
      input.dispatchEvent(new InputEvent("input", { bubbles: true, inputType: "insertText", data: nextValue }));
      input.dispatchEvent(new Event("change", { bubbles: true }));
    },
    value,
  );
  await page.waitForFunction(
    (selector, expected) => document.querySelector(selector)?.value === expected,
    {},
    selector,
    value,
  );
}

async function selectByLabel(page, label, value) {
  const selector = `select[aria-label='${label}']`;
  await page.waitForSelector(selector);
  await page.select(selector, value);
  await page.waitForFunction((selector, expected) => document.querySelector(selector)?.value === expected, {}, selector, value);
}

async function activeGridText(page) {
  return page.$eval(".ariaGrid [role='gridcell']", (cell) => cell.textContent ?? "");
}

async function dragHeaderResizeHandle(page, groupSelector, label, handleSelector, deltaX, deltaY) {
  const point = await page.evaluate(
    ({ groupSelector, label, handleSelector }) => {
      const groups = [...document.querySelectorAll(groupSelector)];
      const groupIndex = groups.findIndex((candidate) => candidate.querySelector("text")?.textContent?.trim() === label);
      const handle = groupIndex >= 0 ? document.querySelectorAll(handleSelector)[groupIndex] : undefined;
      if (!handle) {
        throw new Error(`Resize handle was not found for ${label}`);
      }
      const rect = handle.getBoundingClientRect();
      return {
        x: rect.left + rect.width / 2,
        y: rect.top + rect.height / 2,
      };
    },
    { groupSelector, label, handleSelector },
  );
  await page.mouse.move(point.x, point.y);
  await page.mouse.down();
  await page.mouse.move(point.x + deltaX, point.y + deltaY, { steps: 6 });
  await page.mouse.up();
}

async function waitForActiveCellFill(page, expectedFill) {
  const normalizedExpected = expectedFill.replace(/\s+/g, "").toLowerCase();
  await page.waitForFunction(
    (expected) => {
      const activeCell = document.querySelector(".activeCell");
      const fill = activeCell?.parentElement?.querySelector(".cellFill");
      if (!fill) {
        return false;
      }
      return getComputedStyle(fill).fill.replace(/\s+/g, "").toLowerCase() === expected;
    },
    {},
    normalizedExpected,
  );
}

async function focusGrid(page) {
  await page.$eval(".sheetScroller", (scroller) => scroller.focus());
  await page.waitForFunction(() => document.activeElement?.classList.contains("sheetScroller"));
}

async function pressShortcut(page, key) {
  const modifier = process.platform === "darwin" ? "Meta" : "Control";
  await page.keyboard.down(modifier);
  await page.keyboard.press(key);
  await page.keyboard.up(modifier);
}

async function testContentSecurityPolicy(page) {
  const content = await page.$eval("meta[http-equiv='Content-Security-Policy']", (meta) => meta.content);
  for (const directive of [
    "default-src 'self'",
    "script-src 'self' 'wasm-unsafe-eval'",
    "style-src 'self' 'unsafe-inline'",
    "connect-src 'self'",
    "worker-src 'self' blob:",
    "object-src 'none'",
    "base-uri 'self'",
    "form-action 'none'",
  ]) {
    assert.ok(content.includes(directive), `CSP is missing directive: ${directive}`);
  }

  const loadedExternalResources = await page.evaluate(() =>
    performance
      .getEntriesByType("resource")
      .map((entry) => entry.name)
      .filter((url) => new URL(url, location.href).origin !== location.origin),
  );
  assert.deepEqual(loadedExternalResources, []);

  const violations = await page.evaluate(async () => {
    const captured = [];
    const onViolation = (event) => {
      captured.push({
        blockedURI: event.blockedURI,
        effectiveDirective: event.effectiveDirective,
        violatedDirective: event.violatedDirective,
      });
    };
    document.addEventListener("securitypolicyviolation", onViolation);

    const script = document.createElement("script");
    script.src = "https://example.com/blocked-by-csp.js";
    document.body.append(script);
    await fetch("https://example.com/blocked-by-csp.json").catch(() => undefined);
    await new Promise((resolve) => setTimeout(resolve, 200));

    document.removeEventListener("securitypolicyviolation", onViolation);
    script.remove();
    return captured;
  });

  assert.ok(violations.some((violation) => violation.effectiveDirective.startsWith("script-src")), "External script was not blocked by CSP");
  assert.ok(violations.some((violation) => violation.effectiveDirective === "connect-src"), "External connection was not blocked by CSP");
}

async function testInitialRender(page) {
  const initialGrid = await page.evaluate(() => ({
    active: document.querySelector(".ariaGrid [role='gridcell']")?.textContent ?? "",
    cellTexts: [...document.querySelectorAll(".cellText")].map((node) => node.textContent?.trim()).filter(Boolean),
    hasCanvasGrid: Boolean(document.querySelector("canvas")),
    freezeLineCount: document.querySelectorAll(".freezeLine").length,
    svgCount: document.querySelectorAll(".sheetSvg").length,
    surface: (() => {
      const scroller = document.querySelector(".sheetScroller")?.getBoundingClientRect();
      const svg = document.querySelector(".sheetSvg")?.getBoundingClientRect();
      const activeCell = document.querySelector(".activeCell")?.getBoundingClientRect();
      return scroller && svg && activeCell
        ? {
            scrollerTop: Math.round(scroller.top),
            svgTop: Math.round(svg.top),
            scrollerLeft: Math.round(scroller.left),
            svgLeft: Math.round(svg.left),
            activeTop: Math.round(activeCell.top),
            activeLeft: Math.round(activeCell.left),
          }
        : null;
    })(),
  }));

  assert.equal(initialGrid.svgCount, 1);
  assert.equal(initialGrid.hasCanvasGrid, false);
  assert.equal(initialGrid.freezeLineCount, 0);
  assert.ok(initialGrid.surface);
  assert.equal(initialGrid.surface.svgTop, initialGrid.surface.scrollerTop);
  assert.equal(initialGrid.surface.svgLeft, initialGrid.surface.scrollerLeft);
  assert.ok(initialGrid.surface.activeTop >= initialGrid.surface.svgTop);
  assert.ok(initialGrid.surface.activeLeft >= initialGrid.surface.svgLeft);
  assert.match(initialGrid.active, /A1\s+1200/);
  assert.ok(initialGrid.cellTexts.includes("Revenue"));
  assert.ok(initialGrid.cellTexts.includes("3005"));
}

async function testExcelRibbonTabs(page) {
  const homeRibbon = await page.evaluate(() => ({
    tabs: [...document.querySelectorAll("[role='tab']")]
      .map((tab) => {
        const value = tab.textContent?.trim() ?? "";
        const midpoint = value.length / 2;
        return value.length % 2 === 0 && value.slice(0, midpoint) === value.slice(midpoint) ? value.slice(0, midpoint) : value;
      })
      .filter(Boolean),
    panelLabel: document.querySelector("[role='tabpanel']")?.getAttribute("aria-label"),
    groups: [...document.querySelectorAll("[role='tabpanel'] [aria-label$=' group']")].map((group) => group.getAttribute("aria-label")),
    quickAccessLabels: [...document.querySelectorAll("[aria-label='Quick access toolbar'] button")]
      .map((button) => button.getAttribute("aria-label") ?? button.textContent?.trim() ?? "")
      .filter(Boolean),
  }));
  assert.deepEqual(homeRibbon.tabs, ["File", "Home", "Insert", "Page Layout", "Formulas", "Data", "Review", "View", "Developer"]);
  assert.equal(homeRibbon.panelLabel, "Home ribbon commands");
  assert.ok(homeRibbon.groups.includes("Clipboard group"));
  assert.ok(homeRibbon.groups.includes("Styles group"));
  assert.ok(homeRibbon.groups.includes("Cells group"));
  assert.ok(homeRibbon.groups.includes("Editing group"));
  assert.deepEqual(homeRibbon.quickAccessLabels, ["Open workbook", "Save workbook", "Undo", "Redo"]);

  await fillInputByLabel(page, "Go to cell", "B2");
  await clickButtonByText(page, "Go");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("B2 Costs"));

  await clickRibbonTab(page, "Data");
  const dataRibbon = await page.evaluate(() => ({
    panelLabel: document.querySelector("[role='tabpanel']")?.getAttribute("aria-label"),
    groups: [...document.querySelectorAll("[role='tabpanel'] [aria-label$=' group']")].map((group) => group.getAttribute("aria-label")),
    buttons: [...document.querySelectorAll("[role='tabpanel'] button")].map((button) => button.textContent?.trim()).filter(Boolean),
  }));
  assert.equal(dataRibbon.panelLabel, "Data ribbon commands");
  assert.deepEqual(dataRibbon.groups, ["Sort & Filter group", "Data Tools group"]);
  assert.ok(dataRibbon.buttons.includes("Apply filter"));
  assert.ok(dataRibbon.buttons.includes("Sort ascending"));
  assert.ok(dataRibbon.buttons.includes("Sort descending"));
  assert.ok(dataRibbon.buttons.includes("Data validation"));

  await fillInputByLabel(page, "Ribbon filter text", "Costs");
  await clickButtonByText(page, "Apply filter");
  await page.waitForFunction(() => {
    const rows = [...document.querySelectorAll(".rowHeaders text")].map((node) => node.textContent?.trim());
    const texts = [...document.querySelectorAll(".cellText")].map((node) => node.textContent?.trim());
    return rows.includes("2") && !rows.includes("3") && texts.includes("Costs") && !texts.includes("Pipeline");
  });
  assert.match(await page.$eval("footer", (footer) => footer.textContent ?? ""), /Filtered B by "Costs"/);

  await clickRibbonTab(page, "View");
  const viewRibbon = await page.evaluate(() => ({
    panelLabel: document.querySelector("[role='tabpanel']")?.getAttribute("aria-label"),
    groups: [...document.querySelectorAll("[role='tabpanel'] [aria-label$=' group']")].map((group) => group.getAttribute("aria-label")),
    buttons: [...document.querySelectorAll("[role='tabpanel'] button")].map((button) => button.textContent?.trim()).filter(Boolean),
  }));
  assert.equal(viewRibbon.panelLabel, "View ribbon commands");
  assert.ok(viewRibbon.groups.includes("Zoom group"));
  assert.ok(viewRibbon.groups.includes("Window group"));
  assert.ok(viewRibbon.buttons.includes("Freeze panes"));
  assert.ok(viewRibbon.buttons.includes("Freeze top row"));
  assert.ok(viewRibbon.buttons.includes("Freeze first column"));

  await clickButtonByText(page, "Freeze panes");
  await page.waitForFunction(() => document.querySelectorAll(".freezeLine").length === 2);
  await clickButtonByText(page, "Unfreeze panes");
  await page.waitForFunction(() => document.querySelectorAll(".freezeLine").length === 0);

  await clickRibbonTab(page, "Developer");
  const developerRibbon = await page.evaluate(() => ({
    panelLabel: document.querySelector("[role='tabpanel']")?.getAttribute("aria-label"),
    groups: [...document.querySelectorAll("[role='tabpanel'] [aria-label$=' group']")].map((group) => group.getAttribute("aria-label")),
    buttons: [...document.querySelectorAll("[role='tabpanel'] button")].map((button) => button.textContent?.trim()).filter(Boolean),
  }));
  assert.equal(developerRibbon.panelLabel, "Developer ribbon commands");
  assert.ok(developerRibbon.groups.includes("Code group"));
  assert.ok(developerRibbon.groups.includes("Controls group"));
  assert.ok(developerRibbon.buttons.includes("Run macro"));
  assert.ok(developerRibbon.buttons.includes("Local fonts"));
}

async function testCellFormatDialog(page) {
  await installSaveAsPicker(page, "formatted.xlsx");

  await submitFormula(page, "0.125");
  await waitForCellText(page, "0.125");
  await clickButtonByText(page, "Format cells");
  await page.waitForSelector("[aria-label='Format Cells dialog']");
  await page.select("select[aria-label='Number format']", "percent");
  await page.waitForFunction(() => document.querySelector("select[aria-label='Number format']")?.value === "percent");
  await clickButtonByText(page, "Apply");
  await waitForCellText(page, "12.50%");
  assert.match(await page.$eval("footer", (footer) => footer.textContent ?? ""), /Applied Percentage format at A1/);

  await submitFormula(page, "0.5");
  await waitForCellText(page, "50.00%");

  await clickRibbonTab(page, "File");
  await clickButtonByLabel(page, "Save as");
  await page.waitForFunction(
    () => window.__savePickerCount === 1 && window.__savedWorkbookClosed === true && Array.isArray(window.__savedWorkbookWrites) && window.__savedWorkbookWrites.length > 0,
  );

  const bytes = await savedWorkbookBytes(page);
  const zip = await JSZip.loadAsync(bytes);
  const sheetXml = await zip.file("xl/worksheets/sheet1.xml").async("text");
  const stylesXml = await zip.file("xl/styles.xml").async("text");
  const a1Match = sheetXml.match(/<c r="A1" s="(\d+)"><v>0\.5<\/v><\/c>/);

  assert.ok(a1Match, sheetXml);
  assert.ok(Number(a1Match[1]) > 0);
  assert.match(stylesXml, /numFmtId="10"/);
  assert.match(stylesXml, /applyNumberFormat="1"/);
}

async function testAlignmentMergeControls(page) {
  await installSaveAsPicker(page, "alignment.xlsx");

  await submitFormula(page, "Quarterly revenue forecast needs wrapping");
  await waitForCellText(page, "Quarterly revenue forecast needs wrapping");
  await fillInputByLabel(page, "Row height", "56");
  await clickButtonByText(page, "Apply row");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Set row 1 height to 56px"));
  await clickButtonByText(page, "Wrap text");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Enabled wrap text A1"));
  await page.waitForFunction(() => document.querySelector(".activeCell")?.parentElement?.querySelectorAll(".cellText tspan").length >= 2);

  await fillInputByLabel(page, "Go to cell", "B1");
  await clickButtonByText(page, "Go");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.startsWith("B1"));
  await submitFormula(page, "Merged header");
  await waitForCellText(page, "Merged header");
  await focusGrid(page);
  await page.keyboard.down("Shift");
  await page.keyboard.press("ArrowRight");
  await page.keyboard.up("Shift");
  await clickButtonByText(page, "Merge & Center");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Merged and centered B1:C1"));

  const mergeState = await page.evaluate(() => {
    const active = document.querySelector(".activeCell");
    const group = active?.parentElement;
    const text = group?.querySelector(".cellText");
    return {
      activeWidth: Number(active?.getAttribute("width") ?? "0"),
      anchor: text?.getAttribute("text-anchor"),
      textX: Number(text?.getAttribute("x") ?? "0"),
      activeX: Number(active?.getAttribute("x") ?? "0"),
    };
  });
  assert.ok(mergeState.activeWidth > 180, JSON.stringify(mergeState));
  assert.equal(mergeState.anchor, "middle");
  assert.ok(mergeState.textX > mergeState.activeX + 80, JSON.stringify(mergeState));

  await clickRibbonTab(page, "File");
  await clickButtonByLabel(page, "Save as");
  await page.waitForFunction(
    () => window.__savePickerCount === 1 && window.__savedWorkbookClosed === true && Array.isArray(window.__savedWorkbookWrites) && window.__savedWorkbookWrites.length > 0,
  );

  const bytes = await savedWorkbookBytes(page);
  const zip = await JSZip.loadAsync(bytes);
  const sheetXml = await zip.file("xl/worksheets/sheet1.xml").async("text");
  const stylesXml = await zip.file("xl/styles.xml").async("text");
  assert.match(sheetXml, /<mergeCells count="1"><mergeCell ref="B1:C1"\/><\/mergeCells>/);
  assert.match(sheetXml, /<c r="A1" s="\d+" t="s">/);
  assert.match(sheetXml, /<c r="B1" s="\d+" t="s">/);
  assert.match(stylesXml, /<alignment[^>]*wrapText="1"/);
  assert.match(stylesXml, /<alignment[^>]*horizontal="center"[^>]*vertical="center"/);
}

async function testPageLayoutPrintSetup(page) {
  await installSaveAsPicker(page, "page-layout.xlsx");

  await clickRibbonTab(page, "Page Layout");
  await page.select("select[aria-label='Page orientation']", "landscape");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Page orientation set to landscape"));
  await page.select("select[aria-label='Paper size']", "a4");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Paper size set to A4"));
  await page.select("select[aria-label='Page margins']", "narrow");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Margins set to narrow"));
  await clickButtonByText(page, "Print gridlines");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Print gridlines enabled"));

  const selected = await page.evaluate(() => ({
    orientation: document.querySelector("select[aria-label='Page orientation']")?.value,
    paperSize: document.querySelector("select[aria-label='Paper size']")?.value,
    margins: document.querySelector("select[aria-label='Page margins']")?.value,
  }));
  assert.deepEqual(selected, { orientation: "landscape", paperSize: "a4", margins: "narrow" });

  await clickRibbonTab(page, "File");
  await clickButtonByLabel(page, "Save as");
  await page.waitForFunction(
    () => window.__savePickerCount === 1 && window.__savedWorkbookClosed === true && Array.isArray(window.__savedWorkbookWrites) && window.__savedWorkbookWrites.length > 0,
  );

  const bytes = await savedWorkbookBytes(page);
  const zip = await JSZip.loadAsync(bytes);
  const sheetXml = await zip.file("xl/worksheets/sheet1.xml").async("text");
  assert.match(sheetXml, /<printOptions gridLines="1"\/>/);
  assert.match(sheetXml, /<pageMargins bottom="0\.75" footer="0\.3" header="0\.3" left="0\.25" right="0\.25" top="0\.75"\/>/);
  assert.match(sheetXml, /<pageSetup orientation="landscape" paperSize="9"\/>/);
}

async function testManualCalculationMode(page) {
  await installSaveAsPicker(page, "manual-calculation.xlsx");

  await clickRibbonTab(page, "Formulas");
  await page.select("select[aria-label='Calculation mode']", "manual");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Calculation mode set to manual"));

  await fillInputByLabel(page, "Go to cell", "B1");
  await clickButtonByText(page, "Go");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.startsWith("B1"));
  await submitFormula(page, "=A1*2");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent === "B1 2400");

  await fillInputByLabel(page, "Go to cell", "A1");
  await clickButtonByText(page, "Go");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.startsWith("A1"));
  await submitFormula(page, "10");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent === "A1 10");

  await fillInputByLabel(page, "Go to cell", "B1");
  await clickButtonByText(page, "Go");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent === "B1 2400");
  await clickRibbonTab(page, "Formulas");
  await clickButtonByText(page, "Calculate");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent === "B1 20");

  await clickRibbonTab(page, "File");
  await clickButtonByLabel(page, "Save as");
  await page.waitForFunction(
    () => window.__savePickerCount === 1 && window.__savedWorkbookClosed === true && Array.isArray(window.__savedWorkbookWrites) && window.__savedWorkbookWrites.length > 0,
  );

  const bytes = await savedWorkbookBytes(page);
  const zip = await JSZip.loadAsync(bytes);
  const workbookXml = await zip.file("xl/workbook.xml").async("text");
  assert.match(workbookXml, /<calcPr calcMode="manual"\/>/);
}

async function testConditionalFormattingDialog(page) {
  await installSaveAsPicker(page, "conditional.xlsx");

  await clickButtonByText(page, "Conditional formatting");
  await page.waitForSelector("[aria-label='Conditional Formatting dialog']");
  await fillInputByLabel(page, "Conditional greater than value", "1000");
  await clickButtonByText(page, "Apply conditional formatting");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Conditional formatting set at A1"));
  await waitForActiveCellFill(page, "rgb(255, 242, 204)");

  await submitFormula(page, "500");
  await waitForCellText(page, "500");
  await waitForActiveCellFill(page, "rgb(255, 255, 255)");

  await clickRibbonTab(page, "File");
  await clickButtonByLabel(page, "Save as");
  await page.waitForFunction(
    () => window.__savePickerCount === 1 && window.__savedWorkbookClosed === true && Array.isArray(window.__savedWorkbookWrites) && window.__savedWorkbookWrites.length > 0,
  );

  const bytes = await savedWorkbookBytes(page);
  const zip = await JSZip.loadAsync(bytes);
  const sheetXml = await zip.file("xl/worksheets/sheet1.xml").async("text");
  const stylesXml = await zip.file("xl/styles.xml").async("text");

  assert.match(sheetXml, /<conditionalFormatting sqref="A1:A1">/);
  assert.match(sheetXml, /<cfRule type="cellIs" priority="\d+" operator="greaterThan" dxfId="0"><formula>1000<\/formula><\/cfRule>/);
  assert.match(stylesXml, /<dxfs count="1">/);
  assert.match(stylesXml, /rgb="FFFFF2CC"/);
  assert.match(stylesXml, /rgb="FF7A4D00"/);
}

async function testDataValidationDialog(page) {
  await installSaveAsPicker(page, "validated.xlsx");

  await fillInputByLabel(page, "Go to cell", "C2");
  await clickButtonByText(page, "Go");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent === "C2 ");

  await clickRibbonTab(page, "Data");
  await clickButtonByText(page, "Data validation");
  await page.waitForSelector("[aria-label='Data Validation dialog']");
  await fillInputByLabel(page, "Validation list values", "Open,Closed");
  await clickButtonByText(page, "Apply validation");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Data validation list set at C2"));

  await submitFormula(page, "Open");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent === "C2 Open");

  await submitFormula(page, "Blocked");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Invalid value for C2. Choose: Open, Closed"));
  assert.equal(await activeGridText(page), "C2 Open");
  assert.equal(await formulaValue(page), "Open");

  await clickRibbonTab(page, "File");
  await clickButtonByLabel(page, "Save as");
  await page.waitForFunction(
    () => window.__savePickerCount === 1 && window.__savedWorkbookClosed === true && Array.isArray(window.__savedWorkbookWrites) && window.__savedWorkbookWrites.length > 0,
  );

  const bytes = await savedWorkbookBytes(page);
  const zip = await JSZip.loadAsync(bytes);
  const sheetXml = await zip.file("xl/worksheets/sheet1.xml").async("text");
  assert.match(sheetXml, /<dataValidations count="1">/);
  assert.match(sheetXml, /<dataValidation[^>]*sqref="C2(?::C2)?"[^>]*type="list"/);
  assert.match(sheetXml, /<formula1>&quot;Open,Closed&quot;<\/formula1>/);
}

async function testDecimalDataValidationDialog(page) {
  await installSaveAsPicker(page, "decimal-validation.xlsx");

  await fillInputByLabel(page, "Go to cell", "D2");
  await clickButtonByText(page, "Go");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent === "D2 ");

  await clickRibbonTab(page, "Data");
  await clickButtonByText(page, "Data validation");
  await page.waitForSelector("[aria-label='Data Validation dialog']");
  await selectByLabel(page, "Validation type", "decimal");
  await fillInputByLabel(page, "Validation minimum", "0");
  await fillInputByLabel(page, "Validation maximum", "1");
  await clickButtonByText(page, "Apply validation");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Data validation decimal range set at D2"));

  await submitFormula(page, "0.5");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent === "D2 0.5");

  await submitFormula(page, "2");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Invalid value for D2. Enter a decimal between 0 and 1"));
  assert.equal(await activeGridText(page), "D2 0.5");
  assert.equal(await formulaValue(page), "0.5");

  await clickRibbonTab(page, "File");
  await clickButtonByLabel(page, "Save as");
  await page.waitForFunction(
    () => window.__savePickerCount === 1 && window.__savedWorkbookClosed === true && Array.isArray(window.__savedWorkbookWrites) && window.__savedWorkbookWrites.length > 0,
  );

  const bytes = await savedWorkbookBytes(page);
  const zip = await JSZip.loadAsync(bytes);
  const sheetXml = await zip.file("xl/worksheets/sheet1.xml").async("text");
  assert.match(sheetXml, /<dataValidations count="1">/);
  assert.match(sheetXml, /<dataValidation(?=[^>]*operator="between")(?=[^>]*sqref="D2(?::D2)?")(?=[^>]*type="decimal")[^>]*>/);
  assert.match(sheetXml, /<formula1>0<\/formula1>/);
  assert.match(sheetXml, /<formula2>1<\/formula2>/);
}

async function testSheetProtectionControls(page) {
  await installSaveAsPicker(page, "protected.xlsx");

  await clickRibbonTab(page, "Review");
  await clickButtonByText(page, "Protect sheet");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Protected sheet Sheet1"));

  await submitFormula(page, "999");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Sheet is protected. Unprotect Sheet1 before editing."));
  assert.match(await activeGridText(page), /A1\s+1200/);
  assert.equal(await formulaValue(page), "1200");

  await clickRibbonTab(page, "File");
  await clickButtonByLabel(page, "Save as");
  await page.waitForFunction(
    () => window.__savePickerCount === 1 && window.__savedWorkbookClosed === true && Array.isArray(window.__savedWorkbookWrites) && window.__savedWorkbookWrites.length > 0,
  );
  const bytes = await savedWorkbookBytes(page);
  const zip = await JSZip.loadAsync(bytes);
  const sheetXml = await zip.file("xl/worksheets/sheet1.xml").async("text");
  assert.match(sheetXml, /<sheetProtection[^>]*sheet="1"/);

  await clickRibbonTab(page, "Review");
  await clickButtonByText(page, "Unprotect sheet");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Unprotected sheet Sheet1"));

  await submitFormula(page, "999");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent === "A1 999");
}

async function testCorruptXlsxOpen(page) {
  assert.match(await activeGridText(page), /A1\s+1200/);
  await installOpenWorkbookPicker(page, new TextEncoder().encode("not a valid zip archive"), "broken.xlsx");
  await clickButtonByLabel(page, "Open workbook");
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Failed to open broken.xlsx:"));

  const state = await page.evaluate(() => ({
    active: document.querySelector(".ariaGrid [role='gridcell']")?.textContent ?? "",
    cellTexts: [...document.querySelectorAll(".cellText")].map((node) => node.textContent?.trim()).filter(Boolean),
    status: document.querySelector("footer")?.textContent ?? "",
    currentTab: document.querySelector(".sheetTab[aria-current='page']")?.textContent?.trim() ?? "",
    svgCount: document.querySelectorAll(".sheetSvg").length,
  }));
  assert.match(state.status, /Failed to open broken\.xlsx:/);
  assert.match(state.active, /A1\s+1200/);
  assert.equal(state.currentTab, "Sheet1");
  assert.equal(state.svgCount, 1);
  assert.ok(state.cellTexts.includes("Revenue"));
  assert.ok(state.cellTexts.includes("3005"));
}

async function testScrolledViewport(page) {
  await page.$eval(".sheetScroller", (scroller) => {
    scroller.scrollTop = 720;
    scroller.scrollLeft = 480;
    scroller.dispatchEvent(new Event("scroll", { bubbles: true }));
  });
  await page.waitForFunction(() => {
    const rowLabels = [...document.querySelectorAll(".rowHeaders text")].map((node) => Number(node.textContent));
    const columnLabels = [...document.querySelectorAll(".columnHeaders text")].map((node) => node.textContent?.trim());
    return rowLabels.some((row) => row >= 25) && columnLabels.includes("F");
  });

  const scrolled = await page.evaluate(() => {
    const scroller = document.querySelector(".sheetScroller")?.getBoundingClientRect();
    const svg = document.querySelector(".sheetSvg")?.getBoundingClientRect();
    const hit = scroller ? document.elementFromPoint(scroller.left + 80, scroller.top + 48) : null;
    const rowLabels = [...document.querySelectorAll(".rowHeaders text")].map((node) => Number(node.textContent));
    const columnLabels = [...document.querySelectorAll(".columnHeaders text")].map((node) => node.textContent?.trim()).filter(Boolean);
    return scroller && svg
      ? {
          scrollerTop: Math.round(scroller.top),
          svgTop: Math.round(svg.top),
          scrollerLeft: Math.round(scroller.left),
          svgLeft: Math.round(svg.left),
          hitSvg: Boolean(hit?.closest(".sheetSvg")),
          firstRow: Math.min(...rowLabels),
          columns: columnLabels,
          activeCellCount: document.querySelectorAll(".activeCell").length,
          fillHandleCount: document.querySelectorAll(".fillHandle").length,
        }
      : null;
  });

  assert.ok(scrolled);
  assert.equal(scrolled.svgTop, scrolled.scrollerTop);
  assert.equal(scrolled.svgLeft, scrolled.scrollerLeft);
  assert.equal(scrolled.hitSvg, true);
  assert.ok(scrolled.firstRow >= 25);
  assert.ok(scrolled.columns.includes("F"));
  assert.equal(scrolled.activeCellCount, 0);
  assert.equal(scrolled.fillHandleCount, 0);
}

async function testFrozenPaneViewport(page) {
  await installOpenWorkbookPicker(page, await createFrozenPaneXlsxBytes(), "frozen-pane.xlsx");
  await clickButtonByLabel(page, "Open workbook");
  await waitForCellText(page, "Frozen corner");

  await page.$eval(".sheetScroller", (scroller) => {
    scroller.scrollTop = 696;
    scroller.scrollLeft = 480;
    scroller.dispatchEvent(new Event("scroll", { bubbles: true }));
  });
  await waitForCellText(page, "Body F30");

  const frozen = await page.evaluate(() => {
    const rowLabels = [...document.querySelectorAll(".rowHeaders text")].map((node) => Number(node.textContent));
    const columnLabels = [...document.querySelectorAll(".columnHeaders text")].map((node) => node.textContent?.trim()).filter(Boolean);
    const cellTexts = [...document.querySelectorAll(".cellText")].map((node) => node.textContent?.trim()).filter(Boolean);
    const freezeLines = [...document.querySelectorAll(".freezeLine")].map((line) => {
      const style = getComputedStyle(line);
      return {
        pointerEvents: style.pointerEvents,
        stroke: style.stroke,
        strokeWidth: style.strokeWidth,
      };
    });
    return {
      rowLabels,
      columnLabels,
      cellTexts,
      freezeLines,
    };
  });

  assert.ok(frozen.rowLabels.includes(1), "Frozen row header should remain visible after vertical scroll.");
  assert.ok(frozen.rowLabels.includes(30), "Scrolled body row should render after vertical scroll.");
  assert.ok(frozen.columnLabels.includes("A"), "Frozen column header should remain visible after horizontal scroll.");
  assert.ok(frozen.columnLabels.includes("F"), "Scrolled body column should render after horizontal scroll.");
  for (const text of ["Frozen corner", "Top F", "Side row 30", "Body F30"]) {
    assert.ok(frozen.cellTexts.includes(text), `${text} should be visible in the frozen pane viewport.`);
  }
  assert.equal(frozen.freezeLines.length, 2);
  for (const line of frozen.freezeLines) {
    assert.equal(line.pointerEvents, "none");
    assert.notEqual(line.stroke, "rgb(0, 0, 0)");
    assert.equal(line.strokeWidth, "1px");
  }
}

async function testFreezePaneControls(page) {
  await fillInputByLabel(page, "Go to cell", "B2");
  await clickButtonByText(page, "Go");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("B2 Costs"));

  await clickButtonByText(page, "Freeze panes");
  await page.waitForFunction(() => document.querySelectorAll(".freezeLine").length === 2);

  await page.$eval(".sheetScroller", (scroller) => {
    scroller.scrollTop = 720;
    scroller.scrollLeft = 480;
    scroller.dispatchEvent(new Event("scroll", { bubbles: true }));
  });
  await page.waitForFunction(() => {
    const rowLabels = [...document.querySelectorAll(".rowHeaders text")].map((node) => Number(node.textContent));
    const columnLabels = [...document.querySelectorAll(".columnHeaders text")].map((node) => node.textContent?.trim());
    return rowLabels.includes(1) && rowLabels.some((row) => row >= 25) && columnLabels.includes("A") && columnLabels.includes("F");
  });

  const frozen = await page.evaluate(() => ({
    rowLabels: [...document.querySelectorAll(".rowHeaders text")].map((node) => Number(node.textContent)),
    columnLabels: [...document.querySelectorAll(".columnHeaders text")].map((node) => node.textContent?.trim()).filter(Boolean),
    freezeLines: document.querySelectorAll(".freezeLine").length,
    status: document.querySelector("footer")?.textContent ?? "",
  }));
  assert.equal(frozen.freezeLines, 2);
  assert.equal(frozen.rowLabels.includes(1), true);
  assert.equal(frozen.columnLabels.includes("A"), true);
  assert.match(frozen.status, /Frozen panes above and left of B2/);

  await clickButtonByText(page, "Unfreeze panes");
  await page.waitForFunction(() => document.querySelectorAll(".freezeLine").length === 0);
  assert.match(await page.$eval("footer", (footer) => footer.textContent ?? ""), /Unfrozen panes/);
}

async function testFreezeShortcutControls(page) {
  await installSaveAsPicker(page, "freeze-shortcuts.xlsx");

  await clickRibbonTab(page, "View");
  await clickButtonByText(page, "Freeze top row");
  await page.waitForFunction(() => document.querySelectorAll(".freezeLine").length === 1);
  assert.match(await page.$eval("footer", (footer) => footer.textContent ?? ""), /Frozen top row/);

  await page.$eval(".sheetScroller", (scroller) => {
    scroller.scrollTop = 720;
    scroller.scrollLeft = 480;
    scroller.dispatchEvent(new Event("scroll", { bubbles: true }));
  });
  await page.waitForFunction(() => {
    const rowLabels = [...document.querySelectorAll(".rowHeaders text")].map((node) => Number(node.textContent));
    const columnLabels = [...document.querySelectorAll(".columnHeaders text")].map((node) => node.textContent?.trim());
    return rowLabels.includes(1) && rowLabels.some((row) => row >= 25) && columnLabels.includes("F");
  });

  await clickButtonByText(page, "Freeze first column");
  await page.waitForFunction(() => document.querySelectorAll(".freezeLine").length === 1);
  assert.match(await page.$eval("footer", (footer) => footer.textContent ?? ""), /Frozen first column/);

  await page.$eval(".sheetScroller", (scroller) => {
    scroller.scrollTop = 720;
    scroller.scrollLeft = 480;
    scroller.dispatchEvent(new Event("scroll", { bubbles: true }));
  });
  await page.waitForFunction(() => {
    const rowLabels = [...document.querySelectorAll(".rowHeaders text")].map((node) => Number(node.textContent));
    const columnLabels = [...document.querySelectorAll(".columnHeaders text")].map((node) => node.textContent?.trim());
    return rowLabels.some((row) => row >= 25) && columnLabels.includes("A") && columnLabels.includes("F");
  });

  const frozen = await page.evaluate(() => ({
    rowLabels: [...document.querySelectorAll(".rowHeaders text")].map((node) => Number(node.textContent)),
    columnLabels: [...document.querySelectorAll(".columnHeaders text")].map((node) => node.textContent?.trim()).filter(Boolean),
    freezeLines: document.querySelectorAll(".freezeLine").length,
  }));
  assert.equal(frozen.freezeLines, 1);
  assert.equal(frozen.columnLabels.includes("A"), true);
  assert.equal(frozen.rowLabels.includes(1), false);

  await clickRibbonTab(page, "File");
  await clickButtonByLabel(page, "Save as");
  await page.waitForFunction(
    () => window.__savePickerCount === 1 && window.__savedWorkbookClosed === true && Array.isArray(window.__savedWorkbookWrites) && window.__savedWorkbookWrites.length > 0,
  );

  const bytes = await savedWorkbookBytes(page);
  const zip = await JSZip.loadAsync(bytes);
  const sheetXml = await zip.file("xl/worksheets/sheet1.xml").async("text");
  assert.match(sheetXml, /<pane xSplit="1" topLeftCell="B1" activePane="topRight" state="frozen"\/>/);
}

async function testFindReplaceGoTo(page) {
  await fillInputByLabel(page, "Find text", "Revenue");
  await clickButtonByText(page, "Find");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("B1 Revenue"));
  await page.waitForFunction(() => document.querySelectorAll(".searchHighlight").length >= 1);

  const found = await page.evaluate(() => ({
    active: document.querySelector(".ariaGrid [role='gridcell']")?.textContent ?? "",
    nameBox: document.querySelector("input[aria-label='Name box']")?.value ?? "",
    activeHighlights: document.querySelectorAll(".activeSearchHighlight").length,
    summary: [...document.querySelectorAll("[aria-live='polite']")].map((node) => node.textContent ?? "").join(" "),
  }));
  assert.match(found.active, /B1\s+Revenue/);
  assert.equal(found.nameBox, "B1");
  assert.equal(found.activeHighlights, 1);
  assert.match(found.summary, /1 of 1/);

  await fillInputByLabel(page, "Replace with", "Bookings");
  await clickButtonByText(page, "Replace");
  await waitForCellText(page, "Bookings");
  await page.waitForFunction(() => ![...document.querySelectorAll(".cellText")].some((node) => node.textContent?.trim() === "Revenue"));
  await page.waitForFunction(() => [...document.querySelectorAll("[aria-live='polite']")].some((node) => node.textContent?.includes("0 matches")));

  const replaced = await page.evaluate(() => ({
    active: document.querySelector(".ariaGrid [role='gridcell']")?.textContent ?? "",
    status: document.querySelector("footer")?.textContent ?? "",
    highlights: document.querySelectorAll(".searchHighlight").length,
  }));
  assert.match(replaced.active, /B1\s+Bookings/);
  assert.match(replaced.status, /Replaced Sheet1!B1/);
  assert.equal(replaced.highlights, 0);

  await fillInputByLabel(page, "Go to cell", "A5");
  await clickButtonByText(page, "Go");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("A5 3005"));
  assert.equal(await page.$eval("input[aria-label='Name box']", (input) => input.value), "A5");
}

async function testHeaderSelection(page) {
  await page.evaluate(() => {
    const columnB = [...document.querySelectorAll(".columnHeaders g")].find((group) => group.querySelector("text")?.textContent?.trim() === "B");
    if (!columnB) {
      throw new Error("Column B header was not found.");
    }
    columnB.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true }));
  });
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.startsWith("B1"));
  const columnSelection = await page.evaluate(() => ({
    active: document.querySelector(".ariaGrid [role='gridcell']")?.textContent ?? "",
    nameBox: document.querySelector("input[aria-label='Name box']")?.value ?? "",
    selectedHeaders: [...document.querySelectorAll(".columnHeaders .selectedHeader")]
      .map((rect) => rect.closest("g")?.querySelector("text")?.textContent?.trim())
      .filter(Boolean),
    selectedTexts: [...document.querySelectorAll(".selectedCell")]
      .map((rect) => rect.nextElementSibling?.getAttribute("x"))
      .filter(Boolean),
    status: document.querySelector("footer")?.textContent ?? "",
  }));
  assert.match(columnSelection.active, /B1\s+Revenue/);
  assert.equal(columnSelection.nameBox, "B1");
  assert.deepEqual(columnSelection.selectedHeaders, ["B"]);
  assert.ok(columnSelection.selectedTexts.length >= 3);
  assert.match(columnSelection.status, /Selected column B/);

  await page.evaluate(() => {
    const row2 = [...document.querySelectorAll(".rowHeaders g")].find((group) => group.querySelector("text")?.textContent?.trim() === "2");
    if (!row2) {
      throw new Error("Row 2 header was not found.");
    }
    row2.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true }));
  });
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.startsWith("A2"));
  const rowSelection = await page.evaluate(() => ({
    active: document.querySelector(".ariaGrid [role='gridcell']")?.textContent ?? "",
    nameBox: document.querySelector("input[aria-label='Name box']")?.value ?? "",
    selectedHeaders: [...document.querySelectorAll(".rowHeaders .selectedHeader")]
      .map((rect) => rect.closest("g")?.querySelector("text")?.textContent?.trim())
      .filter(Boolean),
    selectedCells: document.querySelectorAll(".selectedCell").length,
    status: document.querySelector("footer")?.textContent ?? "",
  }));
  assert.match(rowSelection.active, /A2\s+875/);
  assert.equal(rowSelection.nameBox, "A2");
  assert.deepEqual(rowSelection.selectedHeaders, ["2"]);
  assert.ok(rowSelection.selectedCells >= 2);
  assert.match(rowSelection.status, /Selected row 2/);

  await page.evaluate(() => {
    const corner = document.querySelector(".cornerHeader");
    if (!corner) {
      throw new Error("Corner header was not found.");
    }
    corner.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true }));
  });
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.startsWith("A1"));
  const allSelection = await page.evaluate(() => ({
    active: document.querySelector(".ariaGrid [role='gridcell']")?.textContent ?? "",
    selectedColumnHeaders: document.querySelectorAll(".columnHeaders .selectedHeader").length,
    selectedRowHeaders: document.querySelectorAll(".rowHeaders .selectedHeader").length,
    visibleColumns: document.querySelectorAll(".columnHeaders g").length,
    visibleRows: document.querySelectorAll(".rowHeaders g").length,
    selectedCells: document.querySelectorAll(".selectedCell").length,
    status: document.querySelector("footer")?.textContent ?? "",
  }));
  assert.match(allSelection.active, /A1\s+1200/);
  assert.equal(allSelection.selectedColumnHeaders, allSelection.visibleColumns);
  assert.equal(allSelection.selectedRowHeaders, allSelection.visibleRows);
  assert.ok(allSelection.selectedCells >= allSelection.visibleRows * Math.min(2, allSelection.visibleColumns));
  assert.match(allSelection.status, /Selected all cells/);
}

async function testInsertDeleteControls(page) {
  await fillInputByLabel(page, "Go to cell", "B2");
  await clickButtonByText(page, "Go");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("B2 Costs"));

  await clickButtonByText(page, "Insert row");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent === "B2 ");
  await fillInputByLabel(page, "Go to cell", "B3");
  await clickButtonByText(page, "Go");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("B3 Costs"));

  await fillInputByLabel(page, "Go to cell", "B2");
  await clickButtonByText(page, "Go");
  await clickButtonByText(page, "Delete row");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("B2 Costs"));
  assert.match(await page.$eval("footer", (footer) => footer.textContent ?? ""), /Deleted row 2/);

  await clickButtonByText(page, "Insert column");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent === "B2 ");
  await fillInputByLabel(page, "Go to cell", "C2");
  await clickButtonByText(page, "Go");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("C2 Costs"));

  await fillInputByLabel(page, "Go to cell", "B2");
  await clickButtonByText(page, "Go");
  await clickButtonByText(page, "Delete column");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("B2 Costs"));
  assert.match(await page.$eval("footer", (footer) => footer.textContent ?? ""), /Deleted column B/);
}

async function testCellContextMenu(page) {
  await fillInputByLabel(page, "Go to cell", "B2");
  await clickButtonByText(page, "Go");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("B2 Costs"));

  await openContextMenuForActiveCell(page);
  await page.waitForFunction(() => document.querySelector("[role='menu']")?.getAttribute("aria-label") === "Cell menu for B2");
  const menuItems = await page.evaluate(() => [...document.querySelectorAll("[role='menu'] [role='menuitem']")].map((item) => item.textContent?.trim()));
  assert.deepEqual(menuItems, ["Insert row", "Delete row", "Insert column", "Delete column", "Hide row", "Hide column", "Freeze panes", "Unfreeze panes"]);

  await clickMenuItemByText(page, "Insert column");
  await page.waitForFunction(() => (document.querySelector(".ariaGrid [role='gridcell']")?.textContent ?? "").trim() === "B2");
  assert.match(await page.$eval("footer", (footer) => footer.textContent ?? ""), /Inserted column B/);

  await openContextMenuForActiveCell(page);
  await clickMenuItemByText(page, "Delete column");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("B2 Costs"));
  assert.match(await page.$eval("footer", (footer) => footer.textContent ?? ""), /Deleted column B/);

  await openContextMenuForActiveCell(page);
  await clickMenuItemByText(page, "Freeze panes");
  await page.waitForFunction(() => document.querySelectorAll(".freezeLine").length === 2);
  assert.match(await page.$eval("footer", (footer) => footer.textContent ?? ""), /Frozen panes above and left of B2/);

  await openContextMenuForActiveCell(page);
  await clickMenuItemByText(page, "Unfreeze panes");
  await page.waitForFunction(() => document.querySelectorAll(".freezeLine").length === 0);
  assert.match(await page.$eval("footer", (footer) => footer.textContent ?? ""), /Unfrozen panes/);
}

async function testHeaderContextMenus(page) {
  await openHeaderContextMenu(page, ".columnHeaders g", "B");
  await page.waitForFunction(() => document.querySelector("[role='menu']")?.getAttribute("aria-label") === "Column menu for B");
  let menuItems = await page.evaluate(() => [...document.querySelectorAll("[role='menu'] [role='menuitem']")].map((item) => item.textContent?.trim()));
  assert.deepEqual(menuItems, ["Insert column", "Delete column", "Hide column", "Unhide hidden columns", "Unhide all"]);
  await clickMenuItemByText(page, "Hide column");
  await page.waitForFunction(() => document.querySelector("input[aria-label='Name box']")?.value === "C1");
  let headers = await page.evaluate(() => [...document.querySelectorAll(".columnHeaders text")].map((node) => node.textContent?.trim()).filter(Boolean));
  assert.equal(headers.includes("B"), false);
  assert.equal(headers.includes("C"), true);

  await openHeaderContextMenu(page, ".columnHeaders g", "C");
  await clickMenuItemByText(page, "Unhide hidden columns");
  await page.waitForFunction(() => [...document.querySelectorAll(".columnHeaders text")].some((node) => node.textContent?.trim() === "B"));
  headers = await page.evaluate(() => [...document.querySelectorAll(".columnHeaders text")].map((node) => node.textContent?.trim()).filter(Boolean));
  assert.equal(headers.includes("B"), true);
  assert.match(await page.$eval("footer", (footer) => footer.textContent ?? ""), /Unhid column B/);

  await openHeaderContextMenu(page, ".rowHeaders g", "2");
  await page.waitForFunction(() => document.querySelector("[role='menu']")?.getAttribute("aria-label") === "Row menu for 2");
  menuItems = await page.evaluate(() => [...document.querySelectorAll("[role='menu'] [role='menuitem']")].map((item) => item.textContent?.trim()));
  assert.deepEqual(menuItems, ["Insert row", "Delete row", "Hide row", "Unhide hidden rows", "Unhide all"]);
  await clickMenuItemByText(page, "Hide row");
  await page.waitForFunction(() => document.querySelector("input[aria-label='Name box']")?.value === "A3");
  let rows = await page.evaluate(() => [...document.querySelectorAll(".rowHeaders text")].map((node) => node.textContent?.trim()).filter(Boolean));
  assert.equal(rows.includes("2"), false);
  assert.equal(rows.includes("3"), true);

  await openHeaderContextMenu(page, ".rowHeaders g", "3");
  await clickMenuItemByText(page, "Unhide hidden rows");
  await page.waitForFunction(() => [...document.querySelectorAll(".rowHeaders text")].some((node) => node.textContent?.trim() === "2"));
  rows = await page.evaluate(() => [...document.querySelectorAll(".rowHeaders text")].map((node) => node.textContent?.trim()).filter(Boolean));
  assert.equal(rows.includes("2"), true);
  assert.match(await page.$eval("footer", (footer) => footer.textContent ?? ""), /Unhid row 2/);
}

async function testRowColumnLayoutControls(page) {
  await fillInputByLabel(page, "Go to cell", "B2");
  await clickButtonByText(page, "Go");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("B2 Costs"));

  await fillInputByLabel(page, "Column width", "160");
  await clickButtonByText(page, "Apply column");
  await page.waitForFunction(() => {
    const group = [...document.querySelectorAll(".columnHeaders g")].find((candidate) => candidate.querySelector("text")?.textContent?.trim() === "B");
    return group?.querySelector("rect")?.getAttribute("width") === "160";
  });

  await fillInputByLabel(page, "Row height", "44");
  await clickButtonByText(page, "Apply row");
  await page.waitForFunction(() => {
    const group = [...document.querySelectorAll(".rowHeaders g")].find((candidate) => candidate.querySelector("text")?.textContent?.trim() === "2");
    return group?.querySelector("rect")?.getAttribute("height") === "44";
  });

  const resized = await page.evaluate(() => ({
    columnWidth: [...document.querySelectorAll(".columnHeaders g")]
      .find((candidate) => candidate.querySelector("text")?.textContent?.trim() === "B")
      ?.querySelector("rect")
      ?.getAttribute("width"),
    rowHeight: [...document.querySelectorAll(".rowHeaders g")]
      .find((candidate) => candidate.querySelector("text")?.textContent?.trim() === "2")
      ?.querySelector("rect")
      ?.getAttribute("height"),
    status: document.querySelector("footer")?.textContent ?? "",
  }));
  assert.equal(resized.columnWidth, "160");
  assert.equal(resized.rowHeight, "44");
  assert.match(resized.status, /Set row 2 height to 44px/);

  await clickButtonByText(page, "Hide column");
  await page.waitForFunction(() => document.querySelector("input[aria-label='Name box']")?.value === "C2");
  const hiddenColumn = await page.evaluate(() => [...document.querySelectorAll(".columnHeaders text")].map((node) => node.textContent?.trim()).filter(Boolean));
  assert.equal(hiddenColumn.includes("B"), false);
  assert.equal(hiddenColumn.includes("C"), true);

  await clickButtonByText(page, "Hide row");
  await page.waitForFunction(() => document.querySelector("input[aria-label='Name box']")?.value === "C3");
  const hiddenRow = await page.evaluate(() => [...document.querySelectorAll(".rowHeaders text")].map((node) => node.textContent?.trim()).filter(Boolean));
  assert.equal(hiddenRow.includes("2"), false);
  assert.equal(hiddenRow.includes("3"), true);

  await clickButtonByText(page, "Unhide all");
  await page.waitForFunction(() => {
    const columns = [...document.querySelectorAll(".columnHeaders text")].map((node) => node.textContent?.trim());
    const rows = [...document.querySelectorAll(".rowHeaders text")].map((node) => node.textContent?.trim());
    return columns.includes("B") && rows.includes("2");
  });
}

async function testHeaderDragResize(page) {
  await installSaveAsPicker(page, "header-drag-resize.xlsx");

  await dragHeaderResizeHandle(page, ".columnHeaders g", "B", ".columnResizeHandles .columnResizeHandle", 34, 0);
  await page.waitForFunction(() => {
    const group = [...document.querySelectorAll(".columnHeaders g")].find((candidate) => candidate.querySelector("text")?.textContent?.trim() === "B");
    return group?.querySelector(".headerCell")?.getAttribute("width") === "130";
  });

  await dragHeaderResizeHandle(page, ".rowHeaders g", "2", ".rowResizeHandles .rowResizeHandle", 0, 18);
  await page.waitForFunction(() => {
    const group = [...document.querySelectorAll(".rowHeaders g")].find((candidate) => candidate.querySelector("text")?.textContent?.trim() === "2");
    return group?.querySelector(".headerCell")?.getAttribute("height") === "42";
  });

  const resized = await page.evaluate(() => ({
    columnWidth: [...document.querySelectorAll(".columnHeaders g")]
      .find((candidate) => candidate.querySelector("text")?.textContent?.trim() === "B")
      ?.querySelector(".headerCell")
      ?.getAttribute("width"),
    rowHeight: [...document.querySelectorAll(".rowHeaders g")]
      .find((candidate) => candidate.querySelector("text")?.textContent?.trim() === "2")
      ?.querySelector(".headerCell")
      ?.getAttribute("height"),
    status: document.querySelector("footer")?.textContent ?? "",
  }));
  assert.equal(resized.columnWidth, "130");
  assert.equal(resized.rowHeight, "42");
  assert.match(resized.status, /Set row 2 height to 42px/);

  await clickRibbonTab(page, "File");
  await clickButtonByLabel(page, "Save as");
  await page.waitForFunction(
    () => window.__savePickerCount === 1 && window.__savedWorkbookClosed === true && Array.isArray(window.__savedWorkbookWrites) && window.__savedWorkbookWrites.length > 0,
  );

  const bytes = await savedWorkbookBytes(page);
  const zip = await JSZip.loadAsync(bytes);
  const sheetXml = await zip.file("xl/worksheets/sheet1.xml").async("text");
  assert.match(sheetXml, /<col min="2" max="2" width="17\.8571" customWidth="1"\/>/);
  assert.match(sheetXml, /<row r="2" ht="31\.5" customHeight="1">/);
}

async function testFilterAndSortControls(page) {
  await fillInputByLabel(page, "Go to cell", "B2");
  await clickButtonByText(page, "Go");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("B2 Costs"));

  await fillInputByLabel(page, "Filter text", "Costs");
  await clickButtonByText(page, "Apply filter");
  await page.waitForFunction(() => {
    const rows = [...document.querySelectorAll(".rowHeaders text")].map((node) => node.textContent?.trim());
    const texts = [...document.querySelectorAll(".cellText")].map((node) => node.textContent?.trim());
    return rows.includes("2") && !rows.includes("3") && texts.includes("Costs") && !texts.includes("Pipeline");
  });

  const filtered = await page.evaluate(() => ({
    rows: [...document.querySelectorAll(".rowHeaders text")].map((node) => node.textContent?.trim()).filter(Boolean),
    texts: [...document.querySelectorAll(".cellText")].map((node) => node.textContent?.trim()).filter(Boolean),
    status: document.querySelector("footer")?.textContent ?? "",
  }));
  assert.equal(filtered.rows.includes("2"), true);
  assert.equal(filtered.rows.includes("3"), false);
  assert.equal(filtered.texts.includes("Costs"), true);
  assert.equal(filtered.texts.includes("Pipeline"), false);
  assert.match(filtered.status, /Filtered B by "Costs"/);

  await clickButtonByText(page, "Clear filter");
  await page.waitForFunction(() => {
    const rows = [...document.querySelectorAll(".rowHeaders text")].map((node) => node.textContent?.trim());
    const texts = [...document.querySelectorAll(".cellText")].map((node) => node.textContent?.trim());
    return rows.includes("3") && texts.includes("Pipeline");
  });

  await clickButtonByText(page, "Sort descending");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("B2 Total"));
  await page.waitForFunction(() => [...document.querySelectorAll(".cellText")].map((node) => node.textContent?.trim()).includes("Total"));
  assert.match(await activeGridText(page), /B2\s+Total/);

  await clickButtonByText(page, "Sort ascending");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("B2 Costs"));
  assert.match(await activeGridText(page), /B2\s+Costs/);
}

async function testOpenMultiSheetXlsx(page) {
  await installOpenWorkbookPicker(page, await createMultiSheetXlsxBytes());
  await clickButtonByLabel(page, "Open workbook");
  await waitForCellText(page, "First sheet value");

  const initial = await page.evaluate(() => ({
    activeGrid: document.querySelector(".ariaGrid [role='gridcell']")?.textContent ?? "",
    currentTab: document.querySelector(".sheetTab[aria-current='page']")?.textContent?.trim() ?? "",
    tabs: [...document.querySelectorAll(".sheetTab")].map((tab) => tab.textContent?.trim()),
    status: document.querySelector("footer")?.textContent ?? "",
    freezeLineCount: document.querySelectorAll(".freezeLine").length,
  }));
  assert.deepEqual(initial.tabs, ["Sheet1", "Ops"]);
  assert.equal(initial.currentTab, "Sheet1");
  assert.match(initial.activeGrid, /A1\s+First sheet value/);
  assert.match(initial.status, /Opened multi-sheet/);
  assert.equal(initial.freezeLineCount, 0);

  await clickButtonByText(page, "Ops");
  await waitForCellText(page, "Ops sheet value");
  await page.waitForFunction(() => document.querySelector(".sheetTab[aria-current='page']")?.textContent?.trim() === "Ops");
  assert.match(await activeGridText(page), /A1\s+Ops sheet value/);
  assert.equal(await formulaValue(page), "Ops sheet value");

  await clickButtonByText(page, "Sheet1");
  await waitForCellText(page, "First sheet value");
  await page.waitForFunction(() => document.querySelector(".sheetTab[aria-current='page']")?.textContent?.trim() === "Sheet1");
  assert.match(await activeGridText(page), /A1\s+First sheet value/);
}

async function testStyledXlsxRendering(page) {
  await installOpenWorkbookPicker(page, await createStyledXlsxBytes(), "styled.xlsx");
  await clickButtonByLabel(page, "Open workbook");
  await waitForCellText(page, "Styled title");

  const rendered = await page.evaluate(() => {
    function cellStyleFor(label) {
      const group = [...document.querySelectorAll(".sheetSvg g")].find((candidate) =>
        [...candidate.children].some((child) => child.classList?.contains("cellText") && child.textContent?.trim() === label),
      );
      const fill = group?.querySelector(".cellFill");
      const text = group?.querySelector(".cellText");
      if (!fill || !text) {
        return null;
      }
      const fillStyle = getComputedStyle(fill);
      const textStyle = getComputedStyle(text);
      return {
        fill: fillStyle.fill,
        textFill: textStyle.fill,
        fontWeight: textStyle.fontWeight,
        fontStyle: textStyle.fontStyle,
        textDecorationLine: textStyle.textDecorationLine,
        borderLines: [...group.querySelectorAll(".cellStyleBorder")].map((line) => {
          const lineStyle = getComputedStyle(line);
          return {
            stroke: lineStyle.stroke,
            strokeWidth: lineStyle.strokeWidth,
          };
        }),
      };
    }

    return {
      title: cellStyleFor("Styled title"),
      fillOnly: cellStyleFor("Fill only"),
      fontOnly: cellStyleFor("Font only"),
      bordered: cellStyleFor("Bordered"),
      texts: [...document.querySelectorAll(".cellText")].map((node) => node.textContent?.trim()).filter(Boolean),
    };
  });

  assert.ok(rendered.title);
  assert.equal(rendered.title.fill, "rgb(255, 242, 204)");
  assert.equal(rendered.title.textFill, "rgb(21, 96, 130)");
  assert.match(rendered.title.fontWeight, /^(700|bold)$/);
  assert.equal(rendered.title.fontStyle, "italic");
  assert.equal(rendered.title.textDecorationLine, "underline");

  assert.ok(rendered.fillOnly);
  assert.equal(rendered.fillOnly.fill, "rgb(255, 242, 204)");

  assert.ok(rendered.fontOnly);
  assert.equal(rendered.fontOnly.textFill, "rgb(21, 96, 130)");
  assert.match(rendered.fontOnly.fontWeight, /^(700|bold)$/);
  assert.ok(rendered.texts.includes("12.50%"));
  assert.ok(rendered.texts.includes("1/1/23"));
  assert.ok(rendered.texts.includes("$1,234.50"));

  assert.ok(rendered.bordered);
  assert.equal(rendered.bordered.borderLines.length, 4);
  assert.ok(rendered.bordered.borderLines.every((line) => line.stroke === "rgb(21, 96, 130)"));
  assert.ok(rendered.bordered.borderLines.every((line) => line.strokeWidth === "2px"));
}

async function testOpenEditSaveXlsx(page) {
  await installOpenWorkbookPicker(page, await createMultiSheetXlsxBytes());
  await clickButtonByLabel(page, "Open workbook");
  await waitForCellText(page, "First sheet value");

  await submitFormula(page, "Saved from Puppeteer");
  await waitForCellText(page, "Saved from Puppeteer");
  await clickButtonByLabel(page, "Save workbook");
  await page.waitForFunction(
    () => window.__savedWorkbookClosed === true && Array.isArray(window.__savedWorkbookWrites) && window.__savedWorkbookWrites.length > 0,
  );
  await page.waitForFunction(() => document.querySelector("footer")?.textContent?.includes("Saved multi-sheet.xlsx"));

  const saved = await readSavedWorkbook(page);
  assert.deepEqual(saved.sheetNames, ["Sheet1", "Ops"]);
  assert.equal(saved.sheets.Sheet1.A1, "Saved from Puppeteer");
  assert.equal(saved.sheets.Sheet1.A2, "Budget");
  assert.equal(saved.sheets.Ops.A1, "Ops sheet value");
  assert.equal(saved.sheets.Ops.A2, "Runbook");
}

async function testSaveAsAfterPermissionDenied(page) {
  await installDeniedSaveAsScenario(page, await createMultiSheetXlsxBytes());
  await clickButtonByLabel(page, "Open workbook");
  await waitForCellText(page, "First sheet value");

  await submitFormula(page, "Saved after denied permission");
  await waitForCellText(page, "Saved after denied permission");
  await clickButtonByLabel(page, "Save workbook");
  await page.waitForFunction(
    () =>
      window.__existingWriteAttempts === 0 &&
      window.__savePickerCount === 1 &&
      window.__savedWorkbookClosed === true &&
      Array.isArray(window.__savedWorkbookWrites) &&
      window.__savedWorkbookWrites.length > 0,
  );
  await page.waitForFunction(() =>
    document.querySelector("footer")?.textContent?.includes("Saved recovered.xlsx. Write permission denied for multi-sheet.xlsx; saved a copy instead."),
  );

  const saved = await readSavedWorkbook(page);
  assert.equal(await page.evaluate(() => window.__existingQueryPermissionCount), 1);
  assert.equal(await page.evaluate(() => window.__existingRequestPermissionCount), 1);
  assert.deepEqual(saved.sheetNames, ["Sheet1", "Ops"]);
  assert.equal(saved.sheets.Sheet1.A1, "Saved after denied permission");
  assert.equal(saved.sheets.Ops.A1, "Ops sheet value");
}

async function testAutosaveIndexedDb(page) {
  await clearAutosaveDrafts(page);
  await installFileSystemSentinels(page);

  await submitFormula(page, "Autosaved draft value");
  await waitForCellText(page, "Autosaved draft value");
  await page.waitForFunction(async () => {
    const draft = await window.__readAutosaveDraft();
    return draft?.sheet1A1 === "Autosaved draft value";
  });

  const draft = await page.evaluate(async () => ({
    ...(await window.__readAutosaveDraft()),
    openPickerCalls: window.__openPickerCalls,
    savePickerCalls: window.__savePickerCalls,
  }));
  assert.equal(draft.workbookName, "Book1");
  assert.equal(draft.activeSheetId, "sheet-1");
  assert.equal(draft.sheet1A1, "Autosaved draft value");
  assert.equal(draft.sheetCount, 1);
  assert.equal(draft.openPickerCalls, 0);
  assert.equal(draft.savePickerCalls, 0);
  assert.equal(Number.isFinite(draft.savedAt) && draft.savedAt > 0, true);
}

async function testLocalFontQuery(page) {
  await installLocalFonts(page, [
    { family: "Aptos", fullName: "Aptos Regular", postscriptName: "Aptos-Regular", style: "Regular" },
    { family: "Metric Sans", fullName: "Metric Sans Bold", postscriptName: "MetricSans-Bold", style: "Bold" },
  ]);

  assert.equal(await localFontQueryCount(page), 0);
  assert.match(await bodyText(page), /Permission has not been requested/);

  await clickButtonByLabel(page, "Query local fonts");
  await page.waitForFunction(() => document.body.textContent?.includes("Loaded 2 local fonts for metrics-aware rendering."));

  const fontState = await page.evaluate(() => ({
    queryCount: window.__localFontQueryCount,
    body: document.body.textContent ?? "",
    status: document.querySelector("footer")?.textContent ?? "",
  }));
  assert.equal(fontState.queryCount, 1);
  assert.match(fontState.body, /Aptos Regular/);
  assert.match(fontState.body, /Metric Sans Bold/);
  assert.match(fontState.status, /Loaded 2 local fonts for metrics-aware rendering/);
}

async function testLocalFontDenied(page) {
  await installLocalFontFailure(page, "Local font permission denied by test.");

  assert.equal(await localFontQueryCount(page), 0);
  await clickButtonByLabel(page, "Query local fonts");
  await page.waitForFunction(() => document.body.textContent?.includes("Using compatible fallback fonts."));

  const fontState = await page.evaluate(() => ({
    queryCount: window.__localFontQueryCount,
    body: document.body.textContent ?? "",
    status: document.querySelector("footer")?.textContent ?? "",
  }));
  assert.equal(fontState.queryCount, 1);
  assert.match(fontState.body, /Local font permission denied by test\. Using compatible fallback fonts\./);
  assert.match(fontState.body, /Aptos Regular/);
  assert.match(fontState.body, /Calibri Regular/);
  assert.match(fontState.status, /Using compatible fallback fonts/);
}

async function testFormulaBarEditing(page) {
  await submitFormula(page, "1000");
  await waitForCellText(page, "2805");

  await submitFormula(page, "=R2C1+R3C1");
  await page.waitForFunction(() => {
    const texts = [...document.querySelectorAll(".cellText")].map((node) => node.textContent?.trim());
    return texts.includes("1805") && texts.includes("3610");
  });

  await submitFormula(page, '=IF(A2>800,"High","Low")');
  await waitForCellText(page, "High");

  await submitFormula(page, "=AND(A2>800,NOT(A3<900))");
  await waitForCellText(page, "TRUE");

  assert.match(await activeGridText(page), /A1\s+TRUE/);
  assert.equal(await formulaValue(page), "=AND(A2>800,NOT(A3<900))");
}

async function testKeyboardEditUndoRedo(page) {
  await focusGrid(page);
  await page.keyboard.press("ArrowDown");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("A2 875"));

  await page.keyboard.press("Delete");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent === "A2 ");
  await page.waitForFunction(() => ![...document.querySelectorAll(".cellText")].some((node) => node.textContent?.trim() === "875"));
  await waitForCellText(page, "2130");

  await focusGrid(page);
  await pressShortcut(page, "Z");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent?.includes("A2 875"));
  await waitForCellText(page, "3005");

  await focusGrid(page);
  await pressShortcut(page, "Y");
  await page.waitForFunction(() => document.querySelector(".ariaGrid [role='gridcell']")?.textContent === "A2 ");
  await waitForCellText(page, "2130");
}

async function testPasteUndo(page) {
  await focusGrid(page);
  await page.evaluate(() => {
    const scroller = document.querySelector(".sheetScroller");
    if (!scroller) {
      throw new Error("Spreadsheet scroller was not found.");
    }
    scroller.focus();
    const event = new Event("paste", { bubbles: true, cancelable: true });
    Object.defineProperty(event, "clipboardData", {
      value: {
        getData: (type) => (type === "text/plain" ? "Alpha\tBeta\nGamma\tDelta" : ""),
      },
    });
    scroller.dispatchEvent(event);
  });

  for (const text of ["Alpha", "Beta", "Gamma", "Delta"]) {
    await waitForCellText(page, text);
  }

  await focusGrid(page);
  await pressShortcut(page, "Z");
  await page.waitForFunction(() => ![...document.querySelectorAll(".cellText")].some((node) => node.textContent?.trim() === "Alpha"));
  assert.equal((await cellTexts(page)).includes("Alpha"), false);
}

async function testComments(page) {
  const comment = `Puppeteer note ${Date.now()}`;
  const commentArea = await page.waitForSelector("textarea[aria-label='Active cell comment']");
  await commentArea.click();
  await page.keyboard.type(comment);
  await page.waitForFunction(
    (expected) => document.querySelector("textarea[aria-label='Active cell comment']")?.value === expected,
    {},
    comment,
  );
  await clickButtonByText(page, "Save");
  await page.waitForFunction(() => document.querySelectorAll(".commentIndicator").length >= 1);

  const finalState = await page.evaluate(() => ({
    active: document.querySelector(".ariaGrid [role='gridcell']")?.textContent ?? "",
    status: document.querySelector("footer")?.textContent ?? "",
    comments: document.querySelectorAll(".commentIndicator").length,
  }));
  assert.match(finalState.active, /A1\s+1200/);
  assert.equal(finalState.comments, 1);
  assert.match(finalState.status, /Comment updated at A1/);
}

async function installOpenWorkbookPicker(page, bytes, fileName = "multi-sheet.xlsx") {
  await page.evaluate((fileBytes, name) => {
    const data = new Uint8Array(fileBytes);
    window.__savedWorkbookWrites = [];
    window.__savedWorkbookClosed = false;
    Object.defineProperty(window, "showOpenFilePicker", {
      configurable: true,
      value: async () => [
        {
          name,
          kind: "file",
          getFile: async () =>
            new File([data], name, {
              type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            }),
          createWritable: async () => ({
            write: async (chunk) => {
              window.__savedWorkbookWrites.push(chunk);
            },
            close: async () => {
              window.__savedWorkbookClosed = true;
            },
          }),
          queryPermission: async () => "granted",
          requestPermission: async () => "granted",
        },
      ],
    });
  }, Array.from(bytes), fileName);
}

async function installSaveAsPicker(page, fileName = "saved.xlsx") {
  await page.evaluate((name) => {
    window.__savePickerCount = 0;
    window.__savedWorkbookWrites = [];
    window.__savedWorkbookClosed = false;
    Object.defineProperty(window, "showSaveFilePicker", {
      configurable: true,
      value: async () => {
        window.__savePickerCount += 1;
        return {
          name,
          kind: "file",
          getFile: async () =>
            new File([], name, {
              type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            }),
          createWritable: async () => ({
            write: async (chunk) => {
              window.__savedWorkbookWrites.push(chunk);
            },
            close: async () => {
              window.__savedWorkbookClosed = true;
            },
          }),
          queryPermission: async () => "granted",
          requestPermission: async () => "granted",
        };
      },
    });
  }, fileName);
}

async function installDeniedSaveAsScenario(page, bytes) {
  await page.evaluate((fileBytes) => {
    const data = new Uint8Array(fileBytes);
    window.__existingWriteAttempts = 0;
    window.__existingQueryPermissionCount = 0;
    window.__existingRequestPermissionCount = 0;
    window.__savePickerCount = 0;
    window.__savedWorkbookWrites = [];
    window.__savedWorkbookClosed = false;
    Object.defineProperty(window, "showOpenFilePicker", {
      configurable: true,
      value: async () => [
        {
          name: "multi-sheet.xlsx",
          kind: "file",
          getFile: async () =>
            new File([data], "multi-sheet.xlsx", {
              type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            }),
          createWritable: async () => {
            window.__existingWriteAttempts += 1;
            throw new Error("Existing denied handle must not be written.");
          },
          queryPermission: async () => {
            window.__existingQueryPermissionCount += 1;
            return "denied";
          },
          requestPermission: async () => {
            window.__existingRequestPermissionCount += 1;
            return "denied";
          },
        },
      ],
    });
    Object.defineProperty(window, "showSaveFilePicker", {
      configurable: true,
      value: async () => {
        window.__savePickerCount += 1;
        return {
          name: "recovered.xlsx",
          kind: "file",
          getFile: async () =>
            new File([], "recovered.xlsx", {
              type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            }),
          createWritable: async () => ({
            write: async (chunk) => {
              window.__savedWorkbookWrites.push(chunk);
            },
            close: async () => {
              window.__savedWorkbookClosed = true;
            },
          }),
          queryPermission: async () => "granted",
          requestPermission: async () => "granted",
        };
      },
    });
  }, Array.from(bytes));
}

async function clearAutosaveDrafts(page) {
  await page.evaluate(async () => {
    await new Promise((resolve, reject) => {
      const request = indexedDB.deleteDatabase("sheets-autosave");
      request.onsuccess = () => resolve(undefined);
      request.onerror = () => reject(request.error);
      request.onblocked = () => resolve(undefined);
    });
  });
}

async function installFileSystemSentinels(page) {
  await page.evaluate(() => {
    window.__openPickerCalls = 0;
    window.__savePickerCalls = 0;
    Object.defineProperty(window, "showOpenFilePicker", {
      configurable: true,
      value: async () => {
        window.__openPickerCalls += 1;
        throw new Error("Autosave must not open files.");
      },
    });
    Object.defineProperty(window, "showSaveFilePicker", {
      configurable: true,
      value: async () => {
        window.__savePickerCalls += 1;
        throw new Error("Autosave must not save through File System Access.");
      },
    });
    window.__readAutosaveDraft = async () => {
      const db = await new Promise((resolve, reject) => {
        const request = indexedDB.open("sheets-autosave", 1);
        request.onupgradeneeded = () => {
          const db = request.result;
          if (!db.objectStoreNames.contains("drafts")) {
            db.createObjectStore("drafts", { keyPath: "id" });
          }
        };
        request.onsuccess = () => resolve(request.result);
        request.onerror = () => reject(request.error);
      });
      try {
        const record = await new Promise((resolve, reject) => {
          const tx = db.transaction("drafts", "readonly");
          const request = tx.objectStore("drafts").get("latest");
          request.onsuccess = () => resolve(request.result);
          request.onerror = () => reject(request.error);
        });
        if (!record) {
          return null;
        }
        return {
          savedAt: record.savedAt,
          workbookName: record.workbookName,
          activeSheetId: record.activeSheetId,
          sheetCount: record.workbook.worksheets.length,
          sheet1A1: record.workbook.worksheets[0].cells.get("1:1")?.raw ?? "",
        };
      } finally {
        db.close();
      }
    };
  });
}

async function readSavedWorkbook(page) {
  return readWorkbookCells(await savedWorkbookBytes(page));
}

async function savedWorkbookBytes(page) {
  const savedBytes = await page.evaluate(async () => {
    const chunks = window.__savedWorkbookWrites.map((chunk) => {
      if (chunk && typeof chunk === "object" && "data" in chunk) {
        return chunk.data;
      }
      return chunk;
    });
    const blob = new Blob(chunks);
    return Array.from(new Uint8Array(await blob.arrayBuffer()));
  });
  return Uint8Array.from(savedBytes);
}

async function installLocalFonts(page, fonts) {
  await page.evaluate((metadata) => {
    window.__localFontQueryCount = 0;
    Object.defineProperty(window, "queryLocalFonts", {
      configurable: true,
      value: async () => {
        window.__localFontQueryCount += 1;
        return metadata.map((font) => ({
          ...font,
          blob: async () => new Blob([font.postscriptName], { type: "font/otf" }),
        }));
      },
    });
  }, fonts);
}

async function installLocalFontFailure(page, message) {
  await page.evaluate((errorMessage) => {
    window.__localFontQueryCount = 0;
    Object.defineProperty(window, "queryLocalFonts", {
      configurable: true,
      value: async () => {
        window.__localFontQueryCount += 1;
        throw new DOMException(errorMessage, "NotAllowedError");
      },
    });
  }, message);
}

async function localFontQueryCount(page) {
  return page.evaluate(() => window.__localFontQueryCount ?? 0);
}

async function bodyText(page) {
  return page.evaluate(() => document.body.textContent ?? "");
}

async function readWorkbookCells(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const workbookXml = await zip.file("xl/workbook.xml")?.async("text");
  assert.ok(workbookXml, "Saved workbook is missing xl/workbook.xml");
  const sharedStringsXml = await zip.file("xl/sharedStrings.xml")?.async("text");
  const sharedStrings = sharedStringsXml ? readSharedStrings(sharedStringsXml) : [];
  const sheetNames = [...workbookXml.matchAll(/<sheet\b[^>]*\bname="([^"]+)"/g)].map((match) => decodeXml(match[1]));
  const sheets = {};

  for (const [index, sheetName] of sheetNames.entries()) {
    const sheetXml = await zip.file(`xl/worksheets/sheet${index + 1}.xml`)?.async("text");
    assert.ok(sheetXml, `Saved workbook is missing xl/worksheets/sheet${index + 1}.xml`);
    sheets[sheetName] = readSheetCells(sheetXml, sharedStrings);
  }
  return { sheetNames, sheets };
}

function readSharedStrings(xml) {
  return [...xml.matchAll(/<si>([\s\S]*?)<\/si>/g)].map((match) => {
    const text = [...match[1].matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map((textMatch) => textMatch[1]).join("");
    return decodeXml(text);
  });
}

function readSheetCells(xml, sharedStrings) {
  const cells = {};
  for (const match of xml.matchAll(/<c\b([^>]*)>([\s\S]*?)<\/c>/g)) {
    const attrs = match[1];
    const body = match[2];
    const ref = attrs.match(/\br="([^"]+)"/)?.[1];
    if (!ref) {
      continue;
    }
    const type = attrs.match(/\bt="([^"]+)"/)?.[1];
    const value = body.match(/<v>([\s\S]*?)<\/v>/)?.[1] ?? "";
    cells[ref] = type === "s" ? sharedStrings[Number(value)] ?? "" : decodeXml(value);
  }
  return cells;
}

async function createMultiSheetXlsxBytes() {
  const zip = new JSZip();
  zip.file("[Content_Types].xml", contentTypesXml());
  zip.folder("_rels")?.file(".rels", packageRelsXml());
  zip.folder("xl")?.file("workbook.xml", workbookXml());
  zip.folder("xl")?.folder("_rels")?.file("workbook.xml.rels", workbookRelsXml());
  zip.folder("xl")?.file("sharedStrings.xml", sharedStringsXml(["First sheet value", "Budget", "Ops sheet value", "Runbook"]));
  zip.folder("xl")?.folder("worksheets")?.file("sheet1.xml", worksheetXml(0, 1, 41));
  zip.folder("xl")?.folder("worksheets")?.file("sheet2.xml", worksheetXml(2, 3, 82));
  return zip.generateAsync({ type: "uint8array" });
}

async function createFrozenPaneXlsxBytes() {
  const zip = new JSZip();
  zip.file("[Content_Types].xml", contentTypesXml());
  zip.folder("_rels")?.file(".rels", packageRelsXml());
  zip.folder("xl")?.file("workbook.xml", workbookXml());
  zip.folder("xl")?.folder("_rels")?.file("workbook.xml.rels", workbookRelsXml());
  zip.folder("xl")?.file("sharedStrings.xml", sharedStringsXml(["Frozen corner", "Top F", "Side row 30", "Body F30"]));
  zip.folder("xl")?.folder("worksheets")?.file("sheet1.xml", frozenPaneWorksheetXml());
  zip.folder("xl")?.folder("worksheets")?.file("sheet2.xml", worksheetXml(0, 1, 41));
  return zip.generateAsync({ type: "uint8array" });
}

async function createStyledXlsxBytes() {
  const zip = new JSZip();
  zip.file("[Content_Types].xml", styledContentTypesXml());
  zip.folder("_rels")?.file(".rels", packageRelsXml());
  zip.folder("xl")?.file("workbook.xml", workbookXml());
  zip.folder("xl")?.folder("_rels")?.file("workbook.xml.rels", styledWorkbookRelsXml());
  zip.folder("xl")?.file("styles.xml", styledStylesXml());
  zip.folder("xl")?.file("sharedStrings.xml", sharedStringsXml(["Styled title", "Fill only", "Font only", "Plain", "Bordered"]));
  zip.folder("xl")?.folder("worksheets")?.file("sheet1.xml", styledWorksheetXml());
  zip.folder("xl")?.folder("worksheets")?.file("sheet2.xml", worksheetXml(0, 1, 41));
  return zip.generateAsync({ type: "uint8array" });
}

function contentTypesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>`;
}

function styledContentTypesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>`;
}

function packageRelsXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;
}

function workbookXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
    <sheet name="Ops" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>`;
}

function workbookRelsXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>`;
}

function styledWorkbookRelsXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;
}

function sharedStringsXml(values) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${values.length}" uniqueCount="${values.length}">
${values.map((value) => `  <si><t>${escapeXml(value)}</t></si>`).join("\n")}
</sst>`;
}

function worksheetXml(primaryStringIndex, secondaryStringIndex, numberValue) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:B2"/>
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>${primaryStringIndex}</v></c>
      <c r="B1"><v>${numberValue}</v></c>
    </row>
    <row r="2">
      <c r="A2" t="s"><v>${secondaryStringIndex}</v></c>
    </row>
  </sheetData>
</worksheet>`;
}

function frozenPaneWorksheetXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:F30"/>
  <sheetViews>
    <sheetView workbookViewId="0">
      <pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>
    </sheetView>
  </sheetViews>
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>0</v></c>
      <c r="F1" t="s"><v>1</v></c>
    </row>
    <row r="30">
      <c r="A30" t="s"><v>2</v></c>
      <c r="F30" t="s"><v>3</v></c>
    </row>
  </sheetData>
</worksheet>`;
}

function styledWorksheetXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:B4"/>
  <sheetData>
    <row r="1">
      <c r="A1" s="2" t="s"><v>0</v></c>
      <c r="B1" s="3" t="s"><v>1</v></c>
    </row>
    <row r="2">
      <c r="A2" s="1" t="s"><v>2</v></c>
      <c r="B2" t="s"><v>3</v></c>
    </row>
    <row r="3">
      <c r="A3" s="4"><v>0.125</v></c>
      <c r="B3" s="5"><v>44927</v></c>
    </row>
    <row r="4">
      <c r="A4" s="6"><v>1234.5</v></c>
      <c r="B4" s="7" t="s"><v>4</v></c>
    </row>
  </sheetData>
</worksheet>`;
}

function styledStylesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1">
    <numFmt numFmtId="165" formatCode="$#,##0.00"/>
  </numFmts>
  <fonts count="2">
    <font><sz val="11"/><name val="Aptos"/></font>
    <font><b/><i/><u/><color rgb="FF156082"/><sz val="11"/><name val="Aptos"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border/>
    <border>
      <left style="medium"><color rgb="FF156082"/></left>
      <right style="medium"><color rgb="FF156082"/></right>
      <top style="medium"><color rgb="FF156082"/></top>
      <bottom style="medium"><color rgb="FF156082"/></bottom>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="8">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="0" fontId="1" fillId="1" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="0" fontId="0" fillId="1" borderId="0" xfId="0" applyFill="1"/>
    <xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
  </cellXfs>
</styleSheet>`;
}

function escapeXml(value) {
  return value.replace(/[<>&'"]/g, (char) => ({ "<": "&lt;", ">": "&gt;", "&": "&amp;", "'": "&apos;", '"': "&quot;" })[char]);
}

function decodeXml(value) {
  return value.replace(/&(lt|gt|amp|apos|quot);/g, (_, entity) => ({ lt: "<", gt: ">", amp: "&", apos: "'", quot: '"' })[entity]);
}

async function main() {
  const port = await getAvailablePort();
  const url = `http://${HOST}:${port}/`;
  const logs = [];
  const npmCommand = process.platform === "win32" ? "npm.cmd" : "npm";
  const serverProcess = spawn(npmCommand, ["run", "preview", "--", "--host", HOST, "--port", String(port), "--strictPort"], {
    cwd: process.cwd(),
    env: { ...process.env, BROWSER: "none" },
    stdio: ["ignore", "pipe", "pipe"],
  });
  serverProcess.stdout.on("data", (chunk) => logs.push(chunk.toString()));
  serverProcess.stderr.on("data", (chunk) => logs.push(chunk.toString()));

  let browser;
  try {
    await waitForServer(url, serverProcess, logs);
    const executablePath = findBrowserExecutable();
    browser = await puppeteer.launch({
      headless,
      executablePath,
      defaultViewport: { width: 1280, height: 820 },
      args: ["--no-sandbox", "--disable-setuid-sandbox"],
    });

    for (const [name, fn] of tests) {
      await runCase(browser, url, name, fn);
    }
  } finally {
    if (browser) {
      await browser.close();
    }
    await stopServer(serverProcess);
  }
}

await main();
