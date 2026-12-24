import { render, waitFor } from "@testing-library/react";
import React from "react";
import Workbook, { WorkbookInstance } from "../src/components/Workbook";

const cell = (r: number, c: number, v: string | number) => ({
  r,
  c,
  v: { v, m: String(v), ct: { fa: "General", t: "g" } },
});

const pivot = (id: string, r: number, rows: string[]) => ({
  id,
  name: id,
  source: { sheetId: "data", range: { row: [0, 2], column: [0, 1] } },
  anchor: { r, c: 0 },
  rows,
  columns: [],
  values: [{ field: "Sales", aggregate: "sum" }],
  filters: [],
  options: {
    layout: "compact",
    subtotals: "top",
    grandTotalRow: true,
    grandTotalColumn: true,
    preserveFormatting: true,
    autoRefresh: false,
  },
});

it("a report whose source lost a field keeps what it shows", async () => {
  const ref = React.createRef<WorkbookInstance>();
  render(
    <Workbook
      ref={ref}
      lang="en"
      data={[
        {
          name: "Report",
          id: "report",
          order: 0,
          celldata: [cell(0, 0, "Saved"), cell(1, 0, "Pens")],
          pivotTables: [
            pivot("Lost", 0, ["Region", "Product"]),
            pivot("Whole", 20, ["Region"]),
          ],
        } as any,
        {
          name: "Data",
          id: "data",
          order: 1,
          celldata: [
            cell(0, 0, "Region"),
            cell(0, 1, "Sales"),
            cell(1, 0, "East"),
            cell(1, 1, 10),
            cell(2, 0, "West"),
            cell(2, 1, 20),
          ],
        },
      ]}
    />
  );
  await waitFor(
    () => expect(ref.current!.getCellValue(23, 0)).toBe("Grand Total"),
    { timeout: 5000 }
  );
  expect(ref.current!.getCellValue(0, 0)).toBe("Saved");
  expect(ref.current!.getCellValue(1, 0)).toBe("Pens");
});
