/**
 * xlsx -> threaded comments (`sheet.threadedComments`).
 *
 * Reads the sheet's `threadedComment` parts and the workbook's person list
 * (display names, user ids). The legacy "[Threaded comment]" notes Excel
 * writes next to them are skipped by the notes reader; notes without a
 * thread stay notes.
 */
import { commentTextFromMentions } from "@lofcz/tinysheet-core";
import { getcellrange } from "../common/method";
import { internalRelationships } from "../common/relationships";
import {
  decodeXmlEntities,
  decodeXstring,
  isXmlTrue,
  xmlElement,
  xmlElements,
  xmlTags,
} from "./xmlScan";
import type { SheetImportContext } from "./importFeatures";

type Files = SheetImportContext["files"];

const THREADED_REL = /\/threadedComment$/;
const PERSON_REL = /\/person$/;

const stripGuid = (id: string) => id.replace(/^\{|\}$/g, "");

type Person = { id: string; name: string };

/** The workbook's persons: Excel person id -> TinySheet user. */
export function readPersons(files: Files) {
  const persons = new Map<string, Person>();
  const paths = internalRelationships(files, "xl/workbook.xml")
    .filter((rel) => PERSON_REL.test(rel.type))
    .map((rel) => rel.target);
  if (paths.length === 0 && files["xl/persons/person.xml"]) {
    paths.push("xl/persons/person.xml");
  }
  paths.forEach((path) => {
    const xml = files[path];
    if (!xml) return;
    xmlTags(xml, "person").forEach(({ attrs: a }) => {
      if (!a.id) return;
      persons.set(a.id, {
        // keep the host's user id when the file came from TinySheet (or a
        // directory provider); fall back to the person's own id
        id: a.userId || stripGuid(a.id),
        name: decodeXstring(a.displayName || a.userId || ""),
      });
    });
  });
  return persons;
}

function parseDate(dT: string | undefined) {
  if (!dT) return new Date(0).toISOString();
  const withZone = /(Z|[+-]\d\d:?\d\d)$/.test(dT) ? dT : `${dT}Z`;
  const time = Date.parse(withZone);
  return Number.isNaN(time)
    ? new Date(0).toISOString()
    : new Date(time).toISOString();
}

type RawPost = {
  ref: string;
  id: string;
  parentId?: string;
  personId?: string;
  dT?: string;
  done: boolean;
  text: string;
  mentions: { personId: string; start: number; length: number }[];
};

/** The posts of a threadedComment part, in document order. */
export function parseThreadedCommentsXml(xml: string): RawPost[] {
  return xmlElements(xml, "threadedComment")
    .filter(({ attrs: a }) => a.ref && a.id)
    .map(({ attrs: a, inner }) => ({
      ref: a.ref,
      id: a.id,
      parentId: a.parentId,
      personId: a.personId,
      dT: a.dT,
      done: isXmlTrue(a.done),
      // an XML parser reads a CRLF as LF; the positions of mentions count so
      text: decodeXstring(
        decodeXmlEntities(
          (xmlElement(inner, "text")?.inner ?? "").replace(/\r\n?/g, "\n")
        )
      ),
      mentions: xmlTags(inner, "mention").map(({ attrs: m }) => ({
        personId: m.mentionpersonId ?? "",
        start: Number(m.startIndex ?? -1),
        length: Number(m.length ?? 0),
      })),
    }));
}

/** Cells ("r_c") of a sheet that have a threaded comment. */
export function threadedCommentCells(ctx: SheetImportContext) {
  const cells = new Set<string>();
  internalRelationships(ctx.files, ctx.sheetFile)
    .filter((rel) => THREADED_REL.test(rel.type) && ctx.files[rel.target])
    .forEach((rel) => {
      parseThreadedCommentsXml(ctx.files[rel.target]).forEach((p) => {
        const range = getcellrange(p.ref);
        if (range) cells.add(`${range.row[0]}_${range.column[0]}`);
      });
    });
  return cells;
}

/** Threaded comment parts -> `sheet.threadedComments`. */
export function readThreadedComments(ctx: SheetImportContext) {
  const rels = internalRelationships(ctx.files, ctx.sheetFile).filter(
    (rel) => THREADED_REL.test(rel.type) && ctx.files[rel.target]
  );
  if (rels.length === 0) return;
  const persons = readPersons(ctx.files);
  const person = (id: string | undefined) => {
    const p = id ? persons.get(id) : undefined;
    if (p) return { ...p };
    const bare = id ? stripGuid(id) : "unknown";
    return { id: bare, name: bare };
  };

  const threads: any[] = [];
  const byId = new Map<string, any>();
  const byCell = new Map<string, any>();
  rels.forEach((rel) => {
    parseThreadedCommentsXml(ctx.files[rel.target]).forEach((p) => {
      const range = getcellrange(p.ref);
      if (!range) return;
      const text = commentTextFromMentions(
        p.text,
        p.mentions.map((m) => {
          const who = person(m.personId);
          return { ...who, start: m.start, length: m.length };
        })
      );
      const post = {
        id: stripGuid(p.id),
        author: person(p.personId),
        created: parseDate(p.dT),
        text,
      };
      const parent = p.parentId ? byId.get(p.parentId) : undefined;
      if (parent) {
        parent.replies.push(post);
        return;
      }
      const r = range.row[0];
      const c = range.column[0];
      const key = `${r}_${c}`;
      const first = byCell.get(key);
      if (first) {
        // a second root on the same cell: keep it as a reply
        first.replies.push(post);
        byId.set(p.id, first);
        return;
      }
      const thread: any = { ...post, r, c, replies: [] };
      byCell.set(key, thread);
      if (p.done) thread.resolved = true;
      threads.push(thread);
      byId.set(p.id, thread);
    });
  });
  if (threads.length > 0) (ctx.sheet as any).threadedComments = threads;
}
