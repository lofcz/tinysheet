/** Whether a code is one of the formats "w", "w0", "w0.00" of Luckysheet. */
export function isWanFormat(code) {
  return /^w(?:0(?:\.0+)?)?$/i.test(code);
}

/**
 * A number in Chinese groups of four digits, each followed by the sign for a
 * hundred million or ten thousand; a group of zeros is left out. The zeros behind the "w" are the decimals; without them all are shown.
 */
export function formatWan(code, value) {
  const number = Number(value);
  if (Number.isNaN(number)) return value;
  const decimals = code.length > 1 ? Math.max(0, code.length - 3) : null;
  const size = Math.abs(number);
  const text =
    decimals === null
      ? `${Number(size.toPrecision(15))}`
      : size.toFixed(Math.min(decimals, 100));
  const [, whole, fraction] = /^(\d+)(\..*)?$/.exec(text) ?? [];
  // too large or too small for plain digits
  if (whole === undefined) return `${value}`;
  const sign = number < 0 ? "-" : "";
  const yi = whole.slice(0, -8);
  const wan = whole.slice(-8, -4);
  const rest = whole.slice(-4);
  const zero = (digits) => /^0*$/.test(digits);
  let out = yi && `${yi}亿`;
  if (!zero(wan)) out += `${wan}万`;
  if (!out || !zero(rest)) out += rest;
  return sign + out + (fraction ?? "");
}
