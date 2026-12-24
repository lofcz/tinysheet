import { applyPatches, enablePatches, produceWithPatches } from "immer";
import { makeContext, input, cell } from "../formula/helpers";
import { copy, mockClipboard, paste, select } from "../clipboard/helpers";
import { saveHyperlink } from "../../src/modules/hyperlink";
import { insertRowCol } from "../../src/modules/rowcol";
import { filterPatch, opToPatch, patchToOp } from "../../src/utils/patch";

enablePatches();
beforeEach(mockClipboard);

/** Two editors of one workbook: `b` only receives the operations of `a`. */
function pair(prepare) {
  const start = () => {
    const ctx = makeContext();
    prepare(ctx);
    return ctx;
  };
  let a = start();
  let b = start();
  return {
    act(recipe, options) {
      const [next, patches] = produceWithPatches(a, (draft) => {
        recipe(draft);
      });
      a = next;
      const ops = patchToOp(a, filterPatch(patches), options);
      const [received, special] = opToPatch(b, ops);
      b = applyPatches(b, received);
      if (special.length > 0) {
        [b] = produceWithPatches(b, (draft) => {
          recipe(draft);
        });
      }
    },
    links: () =>
      [a, b].map((ctx) => ctx.luckysheetfile.map((s) => s.hyperlink ?? {})),
  };
}

const link = (ctx, r, c, address) => {
  select(ctx, "A1");
  saveHyperlink(ctx, r, c, address, "webpage", address);
};

describe("links of cells changed by another editor", () => {
  test("links pasted on a sheet without links", () => {
    const editors = pair((ctx) => {
      link(ctx, 0, 0, "https://example.com/1");
      link(ctx, 1, 0, "https://example.com/2");
    });
    editors.act((ctx) => {
      copy(ctx, "A1", "A2");
      paste(ctx, "B3", "id_2");
    });
    const [sent, received] = editors.links();
    expect(sent[1]["2_1"].linkAddress).toBe("https://example.com/1");
    expect(sent[1]["3_1"].linkAddress).toBe("https://example.com/2");
    expect(received).toEqual(sent);
  });

  test("links pasted on a sheet with a link at the source's address", () => {
    const editors = pair((ctx) => {
      link(ctx, 0, 0, "https://example.com/1");
      ctx.luckysheetfile[1].hyperlink = {
        "0_0": { linkType: "webpage", linkAddress: "https://example.com/x" },
      };
    });
    editors.act((ctx) => {
      copy(ctx, "A1");
      paste(ctx, "B3", "id_2");
    });
    const [sent, received] = editors.links();
    expect(sent[1]["2_1"].linkAddress).toBe("https://example.com/1");
    expect(received).toEqual(sent);
  });

  test("a linked cell replaced after rows moved it", () => {
    const editors = pair((ctx) => {
      input(ctx, "A3", "x");
      link(ctx, 2, 0, "https://example.com/1");
      insertRowCol(ctx, {
        type: "row",
        index: 0,
        count: 1,
        direction: "lefttop",
        id: "id_1",
      });
    });
    editors.act((ctx) => {
      const { data } = ctx.luckysheetfile[0];
      data[3][0] = { ...cell(ctx, "A4"), bl: 1 };
    });
    const [sent, received] = editors.links();
    expect(sent[0]["3_0"].linkAddress).toBe("https://example.com/1");
    expect(received).toEqual(sent);
  });
});
