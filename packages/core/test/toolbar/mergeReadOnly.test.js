import { makeHost, sheetOf, snapshot, type } from "../editing/historyHarness";
import { mergeCells } from "../../src/modules/merge";

const area = { row: [1, 2], column: [1, 2] };

const sheet = (config, sheetId = "id_1") => {
  const host = makeHost();
  type(host, "B2", "kept", sheetId);
  type(host, "C3", "lost", sheetId);
  host.act((d) => {
    const file = d.luckysheetfile.find(({ id }) => id === sheetId);
    file.config = { ...file.config, ...config };
    if (sheetId === d.currentSheetId) d.config = file.config;
  });
  return host;
};

test.each([
  ["cell", { cellReadOnly: { "2_2": 1 } }, "id_1"],
  ["row", { rowReadOnly: { 2: 1 } }, "id_1"],
  ["column", { colReadOnly: { 1: 1 } }, "id_1"],
  ["cell of another sheet", { cellReadOnly: { "2_2": 1 } }, "id_2"],
])("a read-only %s is not merged", (_what, config, sheetId) => {
  const host = sheet(config, sheetId);
  const before = snapshot(host.ctx);
  host.act((d) => mergeCells(d, sheetId, [area], "merge-all"));
  expect(snapshot(host.ctx)).toEqual(before);
  expect(host.ctx.warnDialog).toBeTruthy();
});

test("nor is a merged area taken apart that reaches into read-only cells", () => {
  const host = sheet({});
  host.act((d) => {
    mergeCells(d, "id_1", [area], "merge-all");
    d.luckysheetfile[0].config.cellReadOnly = { "2_2": 1 };
    d.config = d.luckysheetfile[0].config;
  });
  const before = snapshot(host.ctx);
  host.act((d) =>
    mergeCells(d, "id_1", [{ row: [1, 1], column: [1, 1] }], "merge-cancel")
  );
  expect(snapshot(host.ctx)).toEqual(before);
  host.act((d) => {
    d.config.cellReadOnly = { "8_8": 1 };
    d.luckysheetfile[0].config.cellReadOnly = { "8_8": 1 };
    mergeCells(d, "id_1", [area], "merge-cancel");
  });
  expect(sheetOf(host.ctx).config.merge).toEqual({});
});
