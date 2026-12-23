/**
 * Excel wildcards (`*` any run, `?` one UTF-16 code unit, `~` escapes a
 * wildcard or itself) matched without backtracking: the pieces between the
 * asterisks are located left to right, each at its first possible position,
 * so the work is bounded by pattern length x text length.
 */

// A RegExp's case folding by code unit: characters whose upper case has a
// different length, and non-ASCII characters that would fold into ASCII
// (long s, dotless i), stay as they are.
function foldUnit(ch) {
  const upper = ch.toUpperCase();
  if (upper.length !== 1 || (ch > "\x7f" && upper <= "\x7f")) {
    return ch;
  }
  return upper;
}

/** Fold case, keeping the length and so every index of the text. */
export function foldCase(text) {
  // eslint-disable-next-line no-control-regex
  if (/^[\x00-\x7f]*$/.test(text)) {
    return text.toUpperCase();
  }
  let out = "";
  for (let i = 0; i < text.length; i++) {
    out += foldUnit(text[i]);
  }
  return out;
}

/** The literal between two asterisks, with the positions of its `?`. */
function createPiece(chars, any) {
  const text = foldCase(chars);
  if (!any) {
    return { text };
  }
  const offsets = [];
  for (let i = 0; i < text.length; i++) {
    if (!any.has(i)) {
      offsets.push(i);
    }
  }
  return {
    text,
    offsets: Int32Array.from(offsets),
    codes: Uint16Array.from(offsets, (i) => text.charCodeAt(i)),
  };
}

function parsePattern(pattern) {
  const pieces = [];
  let chars = "";
  let any = null;
  for (let i = 0; i < pattern.length; i++) {
    let ch = pattern[i];
    if (ch === "*") {
      pieces.push(createPiece(chars, any));
      chars = "";
      any = null;
      continue;
    }
    if (ch === "?") {
      any = any || new Set();
      any.add(chars.length);
    } else if (
      ch === "~" &&
      i + 1 < pattern.length &&
      "*?~".includes(pattern[i + 1])
    ) {
      i++;
      ch = pattern[i];
    }
    chars += ch;
  }
  pieces.push(createPiece(chars, any));
  return pieces;
}

function matchesAt(hay, piece, at) {
  const { text, offsets, codes } = piece;
  if (!offsets) {
    return hay.startsWith(text, at);
  }
  if (at + text.length > hay.length) {
    return false;
  }
  for (let i = 0; i < offsets.length; i++) {
    if (hay.charCodeAt(at + offsets[i]) !== codes[i]) {
      return false;
    }
  }
  return true;
}

function findPiece(hay, piece, from) {
  if (!piece.offsets) {
    return hay.indexOf(piece.text, from);
  }
  for (let at = from; at + piece.text.length <= hay.length; at++) {
    if (matchesAt(hay, piece, at)) {
      return at;
    }
  }
  return -1;
}

/**
 * Case-insensitive matcher for an Excel wildcard pattern.
 *
 * @param {String} pattern
 * @returns {{test: function(String): Boolean, search: function(String, Number=): Number}}
 *   `test` matches the whole text; `search` returns the index of the first
 *   match at or after an index, or -1.
 */
export function createWildcardMatcher(pattern) {
  const pieces = parsePattern(pattern);
  const [first] = pieces;
  const last = pieces[pieces.length - 1];

  return {
    test(text) {
      const { length } = text;
      if (pieces.length === 1) {
        return (
          length === first.text.length && matchesAt(foldCase(text), first, 0)
        );
      }
      const end = length - last.text.length;
      let at = first.text.length;
      if (at > end) {
        return false;
      }
      const hay = foldCase(text);
      if (!matchesAt(hay, first, 0) || !matchesAt(hay, last, end)) {
        return false;
      }
      for (let i = 1; i < pieces.length - 1; i++) {
        const found = findPiece(hay, pieces[i], at);
        if (found < 0) {
          return false;
        }
        at = found + pieces[i].text.length;
      }
      return at <= end;
    },

    search(text, from = 0) {
      const hay = foldCase(text);
      const start = findPiece(hay, first, from);
      let at = start;
      for (let i = 0; i < pieces.length && at >= 0; i++) {
        at = findPiece(hay, pieces[i], at);
        if (at >= 0) {
          at += pieces[i].text.length;
        }
      }
      return at < 0 ? -1 : start;
    },
  };
}
