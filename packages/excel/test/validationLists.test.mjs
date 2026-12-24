// Lists over Excel's 255 characters live on a hidden sheet of the file.
import test from "node:test";
import assert from "node:assert/strict";
import { exportToXlsx, parseExcel } from "../dist/index.js";
import { importXlsx, patchZip, readWorkbook, zipText } from "./helpers.mjs";

const items = (count, word = "item") =>
  Array.from({ length: count }, (_, i) => `${word} ${i + 1}`).join(",");

const sheet = (name, dataVerification, extra = {}) => ({
  name,
  celldata: [{ r: 0, c: 0, v: { v: "x", m: "x" } }],
  dataVerification,
  ...extra,
});

const dropdown = (value1, extra = {}) => ({
  type: "dropdown",
  value1,
  prohibitInput: true,
  ...extra,
});

const values = (result) =>
  result.sheets.map((s) =>
    Object.fromEntries(
      Object.entries(s.dataVerification ?? {}).map(([k, v]) => [k, v.value1])
    )
  );

test("long lists are written to a very hidden sheet and come back", async () => {
  const long = items(60);
  const other = `1,2.5,TRUE,007,1e3,"q",a<b,${items(50, "další")}`;
  const rules = [
    { "0_0": dropdown(long), "1_0": dropdown(long), "0_1": dropdown("a,b") },
    { "3_3": dropdown(other, { showDropdown: false }), "4_4": dropdown(long) },
  ];
  const bytes = await exportToXlsx([
    sheet("A", rules[0]),
    sheet("B", rules[1], { status: 1 }),
  ]);
  const workbook = await zipText(bytes, "xl/workbook.xml");
  assert.match(
    workbook,
    /<sheet name="_TinySheetLists"[^>]* state="veryHidden"/
  );
  assert.match(workbook, /activeTab="1"/);
  const xml = await zipText(bytes, "xl/worksheets/sheet1.xml");
  assert.match(xml, /<formula1>_TinySheetLists!\$A\$1:\$A\$60<\/formula1>/);
  assert.match(xml, /<formula1>"a,b"<\/formula1>/);
  const lists = (await readWorkbook(bytes)).getWorksheet("_TinySheetLists");
  // Excel compares the cell entered with these: numbers must be numbers
  assert.deepEqual(
    [61, 62, 63, 64, 65].map((r) => lists.getCell(`A${r}`).value),
    [1, 2.5, true, "007", "1e3"]
  );

  const result = await importXlsx(bytes);
  assert.deepEqual(
    result.sheets.map((s) => [s.name, s.order]),
    [
      ["A", 0],
      ["B", 1],
    ]
  );
  assert.deepEqual(values(result), [
    { "0_0": long, "1_0": long, "0_1": "a,b" },
    { "3_3": other, "4_4": long },
  ]);
  assert.equal(result.sheets[1].dataVerification["3_3"].showDropdown, false);
});

test("a list of exactly 255 characters stays in its rule", async () => {
  const bytes = await exportToXlsx([
    sheet("A", { "0_0": dropdown("x".repeat(255)) }),
  ]);
  assert.doesNotMatch(
    await zipText(bytes, "xl/workbook.xml"),
    /TinySheetLists/
  );
});

test("a sheet that has the name already keeps it", async () => {
  const long = items(60);
  const result = await importXlsx(
    await exportToXlsx([
      sheet("A", { "0_0": dropdown(long) }),
      sheet("_tinysheetlists", undefined, { hide: 1 }),
    ])
  );
  assert.deepEqual(
    result.sheets.map((s) => s.name),
    ["A", "_tinysheetlists"]
  );
  assert.equal(result.sheets[0].dataVerification["0_0"].value1, long);
});

test("an imported workbook keeps its lists through edits", async () => {
  const long = items(60);
  const first = await exportToXlsx([sheet("A", { "0_0": dropdown(long) })]);
  const imported = await parseExcel(Buffer.from(first), "a.xlsx");
  const save = async (edit) => {
    const sheets = imported.sheets.map((s) => ({
      ...s,
      celldata: s.celldata,
      dataVerification: structuredClone(s.dataVerification),
    }));
    edit(sheets[0].dataVerification);
    const diagnostics = [];
    const bytes = await exportToXlsx(sheets, {
      preservation: imported.preservation,
      onDiagnostic: (d) => diagnostics.push(d),
    });
    assert.deepEqual(diagnostics, []);
    const names = [
      ...(await zipText(bytes, "xl/workbook.xml")).matchAll(
        /<sheet name="([^"]*)"/g
      ),
    ].map((m) => m[1]);
    return { names, value: values(await importXlsx(bytes))[0] };
  };
  assert.deepEqual(await save(() => {}), {
    names: ["A", "_TinySheetLists"],
    value: { "0_0": long },
  });
  const longer = items(80, "changed");
  assert.deepEqual(await save((rules) => (rules["0_0"].value1 = longer)), {
    names: ["A", "_TinySheetLists"],
    value: { "0_0": longer },
  });
  assert.deepEqual(await save((rules) => (rules["0_0"].value1 = "a,b")), {
    names: ["A"],
    value: { "0_0": "a,b" },
  });
});

test("a list shortened in Excel is read from the cells", async () => {
  const bytes = await patchZip(
    await exportToXlsx([sheet("A", { "0_0": dropdown(items(60)) })]),
    {
      "xl/worksheets/sheet1.xml": (xml) => xml.replace("$A$60", "$A$2"),
    }
  );
  const imported = await parseExcel(bytes, "a.xlsx");
  assert.equal(
    imported.sheets[0].dataVerification["0_0"].value1,
    "item 1,item 2"
  );
  const sheets = imported.sheets.map((s) => ({
    ...s,
    celldata: s.celldata,
    dataVerification: { "0_0": dropdown(items(70)) },
  }));
  const again = await exportToXlsx(sheets, {
    preservation: imported.preservation,
  });
  assert.equal(values(await importXlsx(again))[0]["0_0"], items(70));
});
