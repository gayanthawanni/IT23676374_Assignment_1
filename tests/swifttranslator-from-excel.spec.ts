import { test, expect, Page, Locator } from "@playwright/test";
import ExcelJS from "exceljs";
import path from "path";
import fs from "fs";

test.setTimeout(10 * 60 * 1000); // 10 minutes

const SITE_URL = "https://swifttranslator.com/";

// Update this if you renamed your Excel differently
const INPUT_EXCEL = path.join(process.cwd(), "it23676374_Assignment1_Test_Cases.xlsx");

// Helper: Sinhala Unicode range
function hasSinhala(text: string) {
  return /[\u0D80-\u0DFF]/.test(text);
}

async function getInputLocator(page: Page): Promise<Locator> {
  // Try common ways first; fall back to first textarea
  const candidates = [
    page.getByPlaceholder(/singlish/i),
    page.locator("textarea").first(),
    page.locator("input[type='text']").first(),
  ];

  for (const loc of candidates) {
    if ((await loc.count()) > 0) return loc.first();
  }
  return page.locator("textarea").first();
}

async function getOutputLocator(page: Page): Promise<Locator> {
  // Output is often a second textarea / readonly textarea / output container.
  const candidates = [
    page.locator("#sinhalaOutput"),
    page.locator("#output"),
    page.locator("textarea[readonly]"),
    page.locator("textarea").nth(1),
    page.locator("[data-testid='output']"),
    page.locator("div:has-text('Sinhala')").locator("..").locator("textarea"),
  ];

  for (const loc of candidates) {
    if ((await loc.count()) > 0) return loc.first();
  }

  // Last fallback: second textarea if exists, else first
  const allTextareas = page.locator("textarea");
  if ((await allTextareas.count()) >= 2) return allTextareas.nth(1);
  return allTextareas.first();
}

async function clearInput(page: Page, input: Locator) {
  // Try Clear button if exists, else fill empty
  const clearBtn = page.getByRole("button", { name: /clear/i });
  if ((await clearBtn.count()) > 0) {
    await clearBtn.first().click();
    return;
  }
  await input.fill("");
}

function normalizeSpecialInputs(raw: string): string {
  const v = (raw ?? "").trim();

  if (v === "<empty>") return "";

  // Your Excel contains a placeholder for a very long paragraph case.
  // Replace it with a real long input (>300 chars).
  if (v.startsWith("[Very long paragraph")) {
    const longSample =
      "dhitvaa suLi kuNaatuva samaGa aethi vuu gQQvathura saha naayayaeem heethuven maarga sQQvarDhana aDhikaariya " +
      "sathu maarga kotas 430k vinaashayata pathva aethi athara, ehi samastha dhiga pramaaNaya kiloomiitar 300k pamaNa " +
      "vana bava pravaahana, mahaamaarga saha naagarika sQQvarDhana amaathYA bimal rathnaayaka saDHahan kaLeeya. ";
    return (longSample + longSample + longSample).trim(); // definitely > 300 chars
  }

  return raw;
}

function decidePassFail(expected: string, actualFromSite: string, inputText: string, tcId: string) {
  const exp = (expected ?? "").trim();
  const out = (actualFromSite ?? "").trim();
  const inp = (inputText ?? "").trim();

  // Empty input cases: output should be empty
  if (inp.length === 0) {
    return out.length === 0 ? "Pass" : "Fail";
  }

  // If expected is Sinhala (clean accuracy cases), compare exact
  if (hasSinhala(exp) && !/error|no translation|failed/i.test(exp)) {
    return out === exp ? "Pass" : "Fail";
  }

  // If expected suggests no output / error, accept empty output OR unchanged output
  if (/error|no translation|failed/i.test(exp) || tcId.startsWith("Neg_UI")) {
    if (out.length === 0) return "Pass";
    // Some translators may still output something; treat as Fail only if clearly wrong requirement
    return "Fail";
  }

  // If input is numbers / punctuation / emoji, often output should stay same
  if (/^[0-9\s]+$/.test(inp) || /^[\p{P}\p{S}\s]+$/u.test(inp)) {
    return out === inp ? "Pass" : "Fail";
  }

  // Otherwise: “robustness” / mixed / messy cases → at least output should update somehow
  // Pass if output is non-empty and not identical to empty.
  if (out.length > 0) return "Pass";

  return "Fail";
}

test.describe("SwiftTranslator - run all test cases from Excel", () => {
  test("Execute all rows and export results to a new Excel file", async ({ page }) => {
    if (!fs.existsSync(INPUT_EXCEL)) {
      throw new Error(`Excel file not found at: ${INPUT_EXCEL}`);
    }

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(INPUT_EXCEL);

    // Your main sheet name has a leading space in the uploaded template
    const sheet = workbook.getWorksheet(" Test cases") || workbook.worksheets[0];

    // Header is at row 5, data begins row 6 (based on the template)
    const START_ROW = 6;

    await page.goto(SITE_URL, { waitUntil: "domcontentloaded" });

    const inputLoc = await getInputLocator(page);
    const outLoc = await getOutputLocator(page);

    for (let r = START_ROW; r <= sheet.rowCount; r++) {
      const row = sheet.getRow(r);

      const tcId = String(row.getCell(1).value ?? "").trim();
      if (!tcId) continue;

      const inputRaw = String(row.getCell(4).value ?? "");
      const expected = String(row.getCell(5).value ?? "");

      const inputText = normalizeSpecialInputs(inputRaw);

      // Execute steps
      await test.step(`${tcId}`, async () => {
        // Clear + type
        await clearInput(page, inputLoc);

        if (inputText.length > 0) {
          await inputLoc.fill(inputText);
        }

        // Wait a moment for real-time conversion
        // (No fixed selectors; output is real-time)
        await page.waitForTimeout(300);

        // Read output text/value
        let out = "";
        // If output is textarea/input, value is better than innerText
        const tagName = await outLoc.evaluate((el) => el.tagName.toLowerCase()).catch(() => "");
        if (tagName === "textarea" || tagName === "input") {
          out = await outLoc.inputValue().catch(() => "");
        } else {
          out = await outLoc.innerText().catch(() => "");
        }

        // Decide pass/fail
        const status = decidePassFail(expected, out, inputText, tcId);

        // Write back results:
        // Column F = Actual output, Column G = Status
        row.getCell(6).value = out || "";
        row.getCell(7).value = status;

        row.commit();
      });
    }

    // Save output file
    const outDir = path.join(process.cwd(), "test-results");
    if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });

    const stamp = new Date().toISOString().replace(/[:.]/g, "-");
    const outFile = path.join(outDir, `it23676374_Assignment1_Test_Cases_EXECUTED_${stamp}.xlsx`);
    await workbook.xlsx.writeFile(outFile);

    // Basic check
    expect(fs.existsSync(outFile)).toBeTruthy();
  });
});
