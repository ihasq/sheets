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
  ["reports corrupt xlsx diagnostics without replacing the workbook", testCorruptXlsxOpen],
  ["keeps the SVG viewport visible while scrolling", testScrolledViewport],
  ["opens a multi-sheet xlsx and switches sheet tabs", testOpenMultiSheetXlsx],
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
  const formulaInput = await page.waitForSelector("input[aria-label='Formula bar']");
  await formulaInput.click();
  await formulaInput.evaluate((input) => {
    input.focus();
    input.select();
  });
  await page.keyboard.type(value);
  await page.waitForFunction((expected) => document.querySelector("input[aria-label='Formula bar']")?.value === expected, {}, value);
  await clickButtonByText(page, "Enter");
}

async function activeGridText(page) {
  return page.$eval(".ariaGrid [role='gridcell']", (cell) => cell.textContent ?? "");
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
        }
      : null;
  });

  assert.ok(scrolled);
  assert.equal(scrolled.svgTop, scrolled.scrollerTop);
  assert.equal(scrolled.svgLeft, scrolled.scrollerLeft);
  assert.equal(scrolled.hitSvg, true);
  assert.ok(scrolled.firstRow >= 25);
  assert.ok(scrolled.columns.includes("F"));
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
  return readWorkbookCells(Uint8Array.from(savedBytes));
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
