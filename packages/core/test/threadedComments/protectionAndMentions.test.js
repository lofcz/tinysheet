import { contextFactory } from "../factories/context";
import {
  addThreadedComment,
  commentTextFromInput,
  deleteThreadedComment,
  deleteThreadedCommentsInRanges,
  getThreadedCommentAt,
  parseCommentText,
  replyToThreadedComment,
} from "../../src/modules/threadedComments";

const ann = { id: "a", name: "Ann" };
const add = (ctx) =>
  addThreadedComment(ctx, { r: 0, c: 0, text: "Hello", author: ann });

describe("comments of a protected sheet", () => {
  const protect = (ctx, editObjects) => {
    ctx.config = { authority: { sheet: 1, editObjects } };
    ctx.luckysheetfile[0].config = ctx.config;
  };

  test("need the permission to edit objects", () => {
    const ctx = contextFactory();
    protect(ctx, 0);
    expect(add(ctx)).toBeNull();
    protect(ctx, 1);
    const thread = add(ctx);
    expect(thread.text).toBe("Hello");
    protect(ctx, 0);
    expect(replyToThreadedComment(ctx, thread.id, "No", ann)).toBeNull();
    expect(deleteThreadedComment(ctx, thread.id)).toBe(false);
    const all = [{ row: [0, 9], column: [0, 9] }];
    expect(deleteThreadedCommentsInRanges(ctx, all)).toBe(0);
    expect(getThreadedCommentAt(ctx, 0, 0)).toEqual(thread);
  });
});

describe("mentions", () => {
  test("a text of open brackets is read in linear time", () => {
    const start = Date.now();
    ["@[", "@[a]("].forEach((part) => {
      const text = part.repeat(200000);
      expect(parseCommentText(text)).toEqual([{ type: "text", text }]);
    });
    expect(Date.now() - start).toBeLessThan(5000);
  });

  test("a longer name is no mention of the shorter one", () => {
    expect(commentTextFromInput("@Annabel, @Ann!", [ann])).toBe(
      "@Annabel, @[Ann](a)!"
    );
  });
});
