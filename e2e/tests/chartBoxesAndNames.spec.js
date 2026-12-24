const { test, expect } = require("../fixtures");
const { openChartBook, chartOf, chartBox, ref } = require("../chartHelpers");
const { openScenario, cells } = require("../dragHelpers");

// Box-and-whisker charts, charts of defined names, filters by icon.

const mark = (page, tag, series = 0) =>
  chartBox(page).locator(`[data-chart-el="series:${series}"] ${tag}`);

test("a chart becomes a box and whisker chart, with its own options", async ({
  page,
}) => {
  await openChartBook(page);
  const box = await chartBox(page).boundingBox();
  await page.mouse.dblclick(box.x + 6, box.y + 6);
  const editor = page.locator(".fortune-chart-editor");
  await expect(editor).toBeVisible();
  await page.evaluate(() =>
    window.__tinysheet.setContext((ctx) => {
      const [chart] = ctx.luckysheetfile[0].charts;
      chart.type = "boxWhisker";
      chart.series.forEach((s) => {
        delete s.categories;
      });
    })
  );
  await expect(mark(page, "rect")).toHaveCount(1);
  await expect(mark(page, "path")).toHaveCount(1);
  await expect(mark(page, "circle")).toHaveCount(0);
  // (the mean marker is in the middle)
  await mark(page, "rect").click({ position: { x: 5, y: 5 } });
  await editor.getByLabel("Show inner points").check();
  await expect(mark(page, "circle")).toHaveCount(5);
  await editor.getByLabel("Show mean markers").uncheck();
  await expect(mark(page, "path")).toHaveCount(0);
  const before = await mark(page, "rect").getAttribute("height");
  await editor.getByLabel("Quartile calculation").selectOption("inclusive");
  await expect(mark(page, "rect")).not.toHaveAttribute("height", before);
  expect((await chartOf(page)).series[0].box).toEqual({
    innerPoints: true,
    meanMarker: false,
    quartileMethod: "inclusive",
  });
});

test("a chart of a name grows with the cells the name counts", async ({
  page,
}) => {
  const sheet = await openChartBook(page, {
    series: [
      {
        name: "Named",
        values: { sheetId: "", row: [0, -1], column: [0, -1], name: "Known" },
        categories: ref(1, 5, 0, 0),
      },
    ],
  });
  await expect(mark(page, "rect")).toHaveCount(0);
  await page.evaluate(() =>
    window.__tinysheet.setContext((ctx) => {
      ctx.luckysheetfile[0].definedNames = [
        {
          name: "Known",
          refersTo: "=OFFSET(Sales!$B$2,0,0,COUNT(Sales!$B$2:$B$20),1)",
        },
      ];
    })
  );
  await expect(mark(page, "rect")).toHaveCount(5);
  await sheet.click(6, 1);
  await page.keyboard.type("90");
  await page.keyboard.press("Enter");
  await expect(mark(page, "rect")).toHaveCount(6);
});

test("a column is filtered by its icons; a hidden button stays hidden", async ({
  page,
}) => {
  const data = {
    name: "S",
    id: "s1",
    order: 0,
    status: 1,
    row: 40,
    column: 10,
    celldata: cells({
      "0,0": "Name",
      "0,1": "Points",
      "1,0": "a",
      "1,1": 1,
      "2,0": "b",
      "2,1": 5,
      "3,0": "c",
      "3,1": 9,
    }).map((cell) => ({
      ...cell,
      v:
        typeof cell.v.v === "number"
          ? { ...cell.v, ct: { fa: "General", t: "n" } }
          : cell.v,
    })),
    filter_select: { row: [0, 3], column: [0, 1], hiddenButtons: [0] },
    luckysheet_conditionformat_save: [
      {
        type: "icons",
        cellrange: [{ row: [1, 3], column: [1, 1] }],
        iconSet: {
          name: "3TrafficLights1",
          thresholds: [
            { type: "num", value: 4 },
            { type: "num", value: 8 },
          ],
        },
      },
    ],
  };
  await openScenario(page, [data]);
  const button = page.locator(".luckysheet-filter-options");
  await expect(button).toHaveCount(1);
  await button.click();
  await page.getByText("Filter by color", { exact: true }).click();
  const menu = page.locator(".luckysheet-filter-bycolor-submenu");
  await expect(menu.getByText("Filter by cell icon")).toBeVisible();
  await expect(menu.locator("canvas")).toHaveCount(3);
  await menu.getByLabel("3TrafficLights1 1").uncheck();
  await menu.getByRole("button").click();
  await expect
    .poll(() =>
      page.evaluate(() =>
        Object.keys(window.__tinysheet.getAllSheets()[0].config.rowhidden ?? {})
      )
    )
    .toEqual(["1"]);
});
