const { test, expect, Sheet } = require("../fixtures");

// 3-D references (Sheet1:Sheet3!A1): picked with Shift+click on a tab,
// following the tabs when they are moved, and back with undo.

const tab = (page, name) =>
  page.locator("#fortune-sheettab-container-c .luckysheet-sheets-item", {
    has: page.locator(".luckysheet-sheets-item-name", { hasText: name }),
  });

test("Shift+click on a tab picks a 3-D reference, moving tabs follows", async ({
  page,
}) => {
  await page.addInitScript(() => {
    window.__e2eScenario = {
      data: ["Total", "Jan", "Feb", "Mar", "Rest"].map((name, i) => ({
        name,
        id: `s${i}`,
        order: i,
        status: i === 0 ? 1 : 0,
        row: 50,
        column: 20,
        celldata: i
          ? [{ r: 2, c: 1, v: { v: 10 ** i, m: String(10 ** i) } }]
          : [],
      })),
    };
  });
  const sheet = new Sheet(page);
  await sheet.open("e2e-harness--scenario");
  await page.waitForFunction(() => window.__tinysheet);

  await sheet.click(0, 0);
  await page.keyboard.type("=SUM(");
  await tab(page, "Jan").click();
  await tab(page, "Mar").click({ modifiers: ["Shift"] });
  await expect(page.locator(".luckysheet-sheets-item-grouped")).toHaveCount(3);
  await sheet.click(2, 1, { wait: false });
  await expect(page.locator("#luckysheet-functionbox-cell")).toHaveText(
    /^=SUM\(Jan:Mar!B3/
  );
  await page.keyboard.press("Enter");
  await expect.poll(() => sheet.formula(0, 0)).toBe("=SUM(Jan:Mar!B3)");
  await expect.poll(() => sheet.value(0, 0)).toBe(1110);
  await expect(page.locator(".luckysheet-sheets-item-grouped")).toHaveCount(0);

  const order = (names) =>
    page.evaluate((list) => {
      window.__tinysheet.setSheetOrder(
        Object.fromEntries(list.map((id, i) => [id, i]))
      );
    }, names);
  // Rest between them, then Jan behind Mar
  await order(["s0", "s1", "s4", "s2", "s3"]);
  await expect.poll(() => sheet.value(0, 0)).toBe(11110);
  await order(["s0", "s4", "s2", "s3", "s1"]);
  await expect.poll(() => sheet.formula(0, 0)).toBe("=SUM(Rest:Mar!B3)");
  await expect.poll(() => sheet.value(0, 0)).toBe(11100);
  await sheet.click(5, 5);
  await page.keyboard.press("Control+z");
  await expect.poll(() => sheet.formula(0, 0)).toBe("=SUM(Jan:Mar!B3)");
  await expect.poll(() => sheet.value(0, 0)).toBe(11110);
});
