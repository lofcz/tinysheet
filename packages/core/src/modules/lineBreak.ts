/**
 * Lines of a cell's text, broken at line feeds and where a line gets too long:
 * after spaces and hyphens and between East Asian characters; a word longer
 * than a line is split.
 */

/** Text in one format. */
export type TextRun = { text: string; measure: (text: string) => number };

/** Whether a width has room on a line. */
type Fits = (width: number) => boolean;

/** A part of a run on a line, characters start to end of its text. */
export type LinePiece = { run: number; start: number; end: number };

// built with RegExp so ES5 type checks accept the flags
/** A character with its accents, and emoji joined into one. */
const CHARACTER = new RegExp(
  "[\\u{1F1E6}-\\u{1F1FF}]{2}|(?:[^\\p{M}]|^)(?:[\\p{M}\\u{1F3FB}-\\u{1F3FF}]|\\u200D[^])*",
  "gu"
);
const LINE_FEED = /\r\n|\r|\n/g;

const CJK =
  "\\u1100-\\u11FF\\u2E80-\\u303F\\u3040-\\uA4CF\\uAC00-\\uD7FF\\uF900-\\uFAFF\\uFE30-\\uFE4F\\uFF00-\\uFFEF";
/** Written without spaces: Thai, Lao, Myanmar, Khmer. */
const NO_SPACES = "\\u0E00-\\u0EFF\\u1000-\\u109F\\u1780-\\u17FF";
const ANY_BREAK = new RegExp(`[${CJK}${NO_SPACES}\\u{20000}-\\u{3FFFF}]`, "u");
const NOT_FIRST =
  /[\p{M}!%),.:;?\]}¢°’”†‡℃、。々〉》」』】〕〗ぁぃぅぇぉっゃゅょゎゝゞ゛゜ァィゥェォッャュョヮヵヶ・ーヽヾ﹐-﹗！％），．：；？］｝～｡｣､･]/u;
const NOT_LAST = /[$(£¥[{‘“〈《「『【〔〖＄（［｛｢￡￥]/;

export function splitCharacters(text: string): string[] {
  return text.match(CHARACTER) ?? [];
}

/** Whether a line can end between two characters, neither of them a space. */
function breaksBetween(before: string, after: string, beforeThat: string) {
  if (/[-\u2010\u2013\u2014]/.test(before))
    return /[\p{L}\p{N}]/u.test(beforeThat) && /[\p{L}\p{N}]/u.test(after);
  if (!ANY_BREAK.test(before) && !ANY_BREAK.test(after)) return false;
  return !NOT_FIRST.test(after) && !NOT_LAST.test(before);
}

type Word = {
  start: number;
  /** End without the spaces after it. */
  end: number;
  next: number;
};

function wordsOf(text: string): Word[] {
  const words: Word[] = [];
  const isSpace = (c: string) => c === " " || c === "\t" || c === "\u3000";
  let start = 0;
  let end = 0;
  let at = 0;
  let before = "";
  let beforeThat = "";
  splitCharacters(text).forEach((c) => {
    if (
      at > 0 &&
      !isSpace(c) &&
      (isSpace(before) || breaksBetween(before, c, beforeThat))
    ) {
      words.push({ start, end, next: at });
      start = at;
      end = at;
    }
    at += c.length;
    if (!isSpace(c)) end = at;
    beforeThat = before;
    before = c;
  });
  if (at > 0) words.push({ start, end, next: at });
  return words;
}

/**
 * The lines of `runs`. `fits` tells whether a width has room on a line; without
 * it only line feeds end one. An empty line has one empty piece.
 */
export function breakLines(
  runs: TextRun[],
  fits: Fits | null,
  /** Called with each line; true: no more lines are needed. */
  isFull: (line: LinePiece[]) => boolean = () => false
): LinePiece[][] {
  const text = runs.map((run) => run.text).join("");
  const starts: number[] = [];
  let length = 0;
  runs.forEach((run) => {
    starts.push(length);
    length += run.text.length;
  });
  const endOf = (run: number) => starts[run + 1] ?? length;

  const lines: LinePiece[][] = [];
  let run = 0;
  const addLine = (from: number, to: number) => {
    while (run < runs.length - 1 && endOf(run) <= from) run += 1;
    const pieces: LinePiece[] = [];
    if (from === to)
      pieces.push({ run, start: from - starts[run], end: from - starts[run] });
    for (let i = run; i < runs.length && starts[i] < to; i += 1) {
      const start = Math.max(from, starts[i]);
      const end = Math.min(to, endOf(i));
      if (end > start)
        pieces.push({ run: i, start: start - starts[i], end: end - starts[i] });
    }
    lines.push(pieces);
    return isFull(pieces);
  };

  /** Widths of a line's text from `from` on, for ends that only grow. */
  const measureFrom = (from: number) => {
    let i = run;
    while (i < runs.length - 1 && endOf(i) <= from) i += 1;
    let start = from;
    let closed = 0;
    const width = (a: number, b: number) =>
      b > a
        ? runs[i].measure(runs[i].text.slice(a - starts[i], b - starts[i]))
        : 0;
    return (to: number) => {
      while (i < runs.length - 1 && endOf(i) < to) {
        closed += width(start, endOf(i));
        start = endOf(i);
        i += 1;
      }
      return closed + width(start, to);
    };
  };

  /** Where a word from `from` to `to` can be split, and how far it was. */
  let split = { to: -1, ends: [] as number[], at: 0 };

  /** How much of a word fits on a line of its own, at least a character. */
  const splitWord = (from: number, to: number, hasRoom: Fits) => {
    if (split.to !== to) {
      let end = from;
      const ends = splitCharacters(text.slice(from, to)).map((c) => {
        end += c.length;
        return end;
      });
      split = { to, ends, at: 0 };
    }
    const { ends, at } = split;
    const roomFor = (n: number) =>
      at + n <= ends.length && hasRoom(measureFrom(from)(ends[at + n - 1]));
    let count = 1;
    let step = 1;
    // a line holds few characters of a very long word
    while (roomFor(count + step)) {
      count += step;
      step *= 2;
    }
    for (; step >= 1; step = Math.floor(step / 2))
      if (roomFor(count + step)) count += step;
    split.at += count;
    return ends[at + count - 1];
  };

  /** Adds the lines of a paragraph; true: no more lines are needed. */
  const addParagraph = (from: number, to: number): boolean => {
    if (!fits || from === to) return addLine(from, to);
    const words = wordsOf(text.slice(from, to));
    let start = from;
    let end = from;
    let widthTo = measureFrom(start);
    for (let k = 0; k < words.length;) {
      const wordEnd = from + words[k].end;
      const next = from + words[k].next;
      if (wordEnd <= start || fits(widthTo(wordEnd))) {
        // spaces that have no room are left out, those of a paragraph's start stay
        end =
          wordEnd <= start || fits(measureFrom(start)(next)) ? next : wordEnd;
        k += 1;
        if (end < next) {
          if (addLine(start, end)) return true;
          start = next;
          end = next;
          widthTo = measureFrom(start);
        }
        continue;
      }
      const cut = end > start ? end : splitWord(start, wordEnd, fits);
      if (addLine(start, cut)) return true;
      if (cut === wordEnd) k += 1;
      start = cut === wordEnd ? next : cut;
      end = start;
      widthTo = measureFrom(start);
    }
    return end > start ? addLine(start, end) : false;
  };

  let from = 0;
  LINE_FEED.lastIndex = 0;
  for (;;) {
    const feed = LINE_FEED.exec(text);
    if (addParagraph(from, feed ? feed.index : length) || !feed) break;
    from = feed.index + feed[0].length;
  }
  return lines;
}
