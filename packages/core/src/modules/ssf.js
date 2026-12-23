/* eslint-disable */
import numeral from "numeral";
import {
  chooseNumberSection,
  formatNumberSection,
  formatTextSection,
  parseSection,
} from "./numberFormatSection";

/* Text of a cell that a number format shows as the number it spells */
const NUMERIC_TEXT = /^\s*[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?\s*$/;

const DEC_31_9999 = 2958465;

var SSF = {};
const make_ssf = function make_ssf(SSF) {
  SSF.version = "0.11.2";

  /* Excel rounds half away from zero, on the decimal representation */
  function rround(val, d) {
    d = d || 0;
    var a = Math.abs(val),
      r;
    var str = "" + a;
    if (str.indexOf("e") === -1)
      r = Number(Math.round(Number(str + "e" + d)) + "e-" + d);
    if (str.indexOf("e") !== -1 || isNaN(r))
      r = Math.round(a * Math.pow(10, d)) / Math.pow(10, d);
    return val < 0 ? -r : r;
  }

  function isgeneral(s, i) {
    i = i || 0;
    return (
      s.length >= 7 + i &&
      (s.charCodeAt(i) | 32) === 103 &&
      (s.charCodeAt(i + 1) | 32) === 101 &&
      (s.charCodeAt(i + 2) | 32) === 110 &&
      (s.charCodeAt(i + 3) | 32) === 101 &&
      (s.charCodeAt(i + 4) | 32) === 114 &&
      (s.charCodeAt(i + 5) | 32) === 97 &&
      (s.charCodeAt(i + 6) | 32) === 108
    );
  }
  var days = [
    ["Sun", "Sunday"],
    ["Mon", "Monday"],
    ["Tue", "Tuesday"],
    ["Wed", "Wednesday"],
    ["Thu", "Thursday"],
    ["Fri", "Friday"],
    ["Sat", "Saturday"],
  ];
  var months = [
    ["J", "Jan", "January"],
    ["F", "Feb", "February"],
    ["M", "Mar", "March"],
    ["A", "Apr", "April"],
    ["M", "May", "May"],
    ["J", "Jun", "June"],
    ["J", "Jul", "July"],
    ["A", "Aug", "August"],
    ["S", "Sep", "September"],
    ["O", "Oct", "October"],
    ["N", "Nov", "November"],
    ["D", "Dec", "December"],
  ];

  function init_table(t) {
    t[0] = "General";
    t[1] = "0";
    t[2] = "0.00";
    t[3] = "#,##0";
    t[4] = "#,##0.00";
    t[9] = "0%";
    t[10] = "0.00%";
    t[11] = "0.00E+00";
    t[12] = "# ?/?";
    t[13] = "# ??/??";
    t[14] = "m/d/yy";
    t[15] = "d-mmm-yy";
    t[16] = "d-mmm";
    t[17] = "mmm-yy";
    t[18] = "h:mm AM/PM";
    t[19] = "h:mm:ss AM/PM";
    t[20] = "h:mm";
    t[21] = "h:mm:ss";
    t[22] = "m/d/yy h:mm";
    t[37] = "#,##0 ;(#,##0)";
    t[38] = "#,##0 ;[Red](#,##0)";
    t[39] = "#,##0.00;(#,##0.00)";
    t[40] = "#,##0.00;[Red](#,##0.00)";
    t[45] = "mm:ss";
    t[46] = "[h]:mm:ss";
    t[47] = "mmss.0";
    t[48] = "##0.0E+0";
    t[49] = "@";
    t[56] = '"上午/下午 "hh"時"mm"分"ss"秒 "';
    t[65535] = "General";
  }
  var table_fmt = {};
  init_table(table_fmt);
  /* Defaults determined by systematically testing in Excel 2019 */
  /* These formats appear to default to other formats in the table */
  var default_map = [];
  var defi = 0;
  //  5 -> 37 ...  8 -> 40
  for (defi = 5; defi <= 8; ++defi) default_map[defi] = 32 + defi;
  // 23 ->  0 ... 26 ->  0
  for (defi = 23; defi <= 26; ++defi) default_map[defi] = 0;
  // 27 -> 14 ... 31 -> 14
  for (defi = 27; defi <= 31; ++defi) default_map[defi] = 14;
  // 50 -> 14 ... 58 -> 14
  for (defi = 50; defi <= 58; ++defi) default_map[defi] = 14;
  // 59 ->  1 ... 62 ->  4
  for (defi = 59; defi <= 62; ++defi) default_map[defi] = defi - 58;
  // 67 ->  9 ... 68 -> 10
  for (defi = 67; defi <= 68; ++defi) default_map[defi] = defi - 58;
  // 72 -> 14 ... 75 -> 17
  for (defi = 72; defi <= 75; ++defi) default_map[defi] = defi - 58;
  // 69 -> 12 ... 71 -> 14
  for (defi = 67; defi <= 68; ++defi) default_map[defi] = defi - 57;
  // 76 -> 20 ... 78 -> 22
  for (defi = 76; defi <= 78; ++defi) default_map[defi] = defi - 56;
  // 79 -> 45 ... 81 -> 47
  for (defi = 79; defi <= 81; ++defi) default_map[defi] = defi - 34;
  // 82 ->  0 ... 65536 -> 0 (omitted)
  /* These formats technically refer to Accounting formats with no equivalent */
  var default_str = [];
  //  5 -- Currency,   0 decimal, black negative
  default_str[5] = default_str[63] = '"$"#,##0_);\\("$"#,##0\\)';
  //  6 -- Currency,   0 decimal, red   negative
  default_str[6] = default_str[64] = '"$"#,##0_);[Red]\\("$"#,##0\\)';
  //  7 -- Currency,   2 decimal, black negative
  default_str[7] = default_str[65] = '"$"#,##0.00_);\\("$"#,##0.00\\)';
  //  8 -- Currency,   2 decimal, red   negative
  default_str[8] = default_str[66] = '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)';
  // 41 -- Accounting, 0 decimal, No Symbol
  default_str[41] = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)';
  // 42 -- Accounting, 0 decimal, $  Symbol
  default_str[42] = '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)';
  // 43 -- Accounting, 2 decimal, No Symbol
  default_str[43] = '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)';
  // 44 -- Accounting, 2 decimal, $  Symbol
  default_str[44] =
    '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)';

  function convert_to_seconds(timeStr) {
    let hours, minutes;

    if (timeStr.includes("AM") || timeStr.includes("PM")) {
      // Handle hh:mm AM/PM format
      const match = timeStr.match(/^(\d{1,2}):(\d{2})\s?(AM|PM)$/i);
      if (!match) return NaN;

      hours = parseInt(match[1], 10);
      minutes = parseInt(match[2], 10);
      const period = match[3].toUpperCase();

      if (hours < 1 || hours > 12 || minutes < 0 || minutes >= 60) {
        return NaN;
      }

      // Convert to 24-hour format
      if (period === "PM" && hours !== 12) {
        hours += 12;
      } else if (period === "AM" && hours === 12) {
        hours = 0;
      }
    } else {
      // Handle hh:mm format
      const [hourPart, minutePart] = timeStr.split(":").map(Number);
      hours = hourPart;
      minutes = minutePart;

      if (
        isNaN(hours) ||
        isNaN(minutes) ||
        hours < 0 ||
        hours > 23 ||
        minutes < 0 ||
        minutes >= 60
      ) {
        return NaN;
      }
    }

    // Convert to seconds
    return hours * 3600 + minutes * 60;
  }

  function parse_date_code(v, opts, b2) {
    if (v > DEC_31_9999 || v < 0) return null;
    var date = v | 0,
      time = Math.floor(86400 * (v - date)),
      dow = 0;
    var dout = [];
    var out = {
      D: date,
      T: time,
      u: 86400 * (v - date) - time,
      y: 0,
      m: 0,
      d: 0,
      H: 0,
      M: 0,
      S: 0,
      q: 0,
    };
    if (Math.abs(out.u) < 1e-6) out.u = 0;
    if (opts && opts.date1904) date += 1462;
    if (out.u > 0.9999) {
      out.u = 0;
      if (++time == 86400) {
        out.T = time = 0;
        ++date;
        ++out.D;
      }
    }
    if (date === 60) {
      dout = b2 ? [1317, 10, 29] : [1900, 2, 29];
      dow = 3;
    } else if (date === 0) {
      dout = b2 ? [1317, 8, 29] : [1900, 1, 0];
      dow = 6;
    } else {
      if (date > 60) --date;
      /* 1 = Jan 1 1900 in Gregorian */
      /* in UTC: a time zone may skip a whole day */
      var d = new Date(Date.UTC(1900, 0, date));
      dout = [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()];
      dow = d.getUTCDay();
      if (date < 60) dow = (dow + 6) % 7;
      /* TODO: month and day of the Hijri calendar */
      if (b2) dout[0] -= 581;
    }

    out.y = dout[0];
    out.m = dout[1];
    out.d = dout[2];
    out.S = time % 60;
    time = Math.floor(time / 60);
    out.M = time % 60;
    time = Math.floor(time / 60);
    out.H = time;
    out.q = dow;
    return out;
  }
  SSF.parse_date_code = parse_date_code;
  var basedate = new Date(1899, 11, 31, 0, 0, 0);
  var dnthresh = basedate.getTime();
  var base1904 = new Date(1900, 2, 1, 0, 0, 0);

  function datenum_local(v, date1904) {
    var epoch = v.getTime();
    if (date1904) epoch -= 1461 * 24 * 60 * 60 * 1000;
    else if (v >= base1904) epoch += 24 * 60 * 60 * 1000;
    return (
      (epoch -
        (dnthresh +
          (v.getTimezoneOffset() - basedate.getTimezoneOffset()) * 60000)) /
      (24 * 60 * 60 * 1000)
    );
  }
  /* The longest 32-bit integer text is "-4294967296", exactly 11 chars */
  function general_fmt_int(v) {
    return v.toString(10);
  }
  SSF._general_int = general_fmt_int;
  /* ECMA-376 18.8.30 numFmt*/
  /* Note: `toPrecision` uses standard form when prec > E and E >= -6 */
  var general_fmt_num = (function make_general_fmt_num() {
    var trailing_zeroes_and_decimal = /(?:\.0*|(\.\d*[1-9])0+)$/;

    function strip_decimal(o) {
      return o.indexOf(".") == -1
        ? o
        : o.replace(trailing_zeroes_and_decimal, "$1");
    }
    /* General Exponential always shows 2 digits exp and trims the mantissa */
    var mantissa_zeroes_and_decimal = /(?:\.0*|(\.\d*[1-9])0+)[Ee]/;
    var exp_with_single_digit = /(E[+-])(\d)$/;

    function normalize_exp(o) {
      if (o.indexOf("E") == -1) return o;
      return o
        .replace(mantissa_zeroes_and_decimal, "$1E")
        .replace(exp_with_single_digit, "$10$2");
    }
    /* exponent >= -9 and <= 9 */
    function small_exp(v) {
      var w = v < 0 ? 12 : 11;
      var o = strip_decimal(v.toFixed(12));
      if (o.length <= w) return o;
      o = v.toPrecision(10);
      if (o.length <= w) return o;
      /* 9999999999.9 has 11 digits once rounded */
      if (Math.abs(v) >= 1e9) return "" + rround(v, 0);
      return Number(v).toExponential(5);
    }
    /* exponent >= 11 or <= -10 likely exponential */
    function large_exp(v) {
      var o = strip_decimal(v.toFixed(11));
      return o.length > (v < 0 ? 12 : 11) || o === "0" || o === "-0"
        ? v.toPrecision(6)
        : o;
    }

    function general_fmt_num_base(v) {
      var V = Math.floor(Math.log(Math.abs(v)) * Math.LOG10E),
        o;
      if (V >= -4 && V <= -1) o = v.toPrecision(10 + V);
      else if (Math.abs(V) <= 9) o = small_exp(v);
      else if (V === 10) {
        o = "" + rround(v, 0);
        if (o.length > (v < 0 ? 12 : 11)) o = large_exp(v);
      } else o = large_exp(v);
      return strip_decimal(normalize_exp(o.toUpperCase()));
    }
    return general_fmt_num_base;
  })();
  SSF._general_num = general_fmt_num;
  /*
        "General" rules:
        - text is passed through ("@")
        - booleans are rendered as TRUE/FALSE
        - "up to 11 characters" displayed for numbers
        - Default date format (code 14) used for Dates
        TODO: technically the display depends on the width of the cell
    */
  function general_fmt(v, opts) {
    switch (typeof v) {
      case "string":
        return v;
      case "boolean":
        return v ? "TRUE" : "FALSE";
      case "number":
        return (v | 0) === v ? v.toString(10) : general_fmt_num(v);
      case "undefined":
        return "";
      case "object":
        if (v == null) return "";
        if (v instanceof Date)
          return format(14, datenum_local(v, opts && opts.date1904), opts);
    }
    throw new Error("unsupported value in General format: " + v);
  }
  SSF._general = general_fmt;

  function split_fmt(fmt) {
    var out = [],
      j = 0;
    for (var i = 0; i < fmt.length; ++i)
      switch (fmt.charCodeAt(i)) {
        case 34 /* '"': everything up to the next one is text */:
          i = fmt.indexOf('"', i + 1);
          if (i < 0)
            throw new Error("Format |" + fmt + "| unterminated string ");
          break;
        case 95:
        case 42:
        case 92:
          /* '_' '*' '\\' */
          ++i;
          break;
        case 59:
          /* ';' */ out[out.length] = fmt.substring(j, i);
          j = i + 1;
      }
    out[out.length] = fmt.substring(j);
    return out;
  }
  SSF._split = split_fmt;

  function fmt_is_date(fmt) {
    var sections;
    try {
      sections = split_fmt(fmt);
    } catch (e) {
      return false;
    }
    return sections.some(function (s) {
      return parseSection(s).kind === "date";
    });
  }
  SSF.is_date = fmt_is_date;

  /* The sections for numbers and the one for text (the last with "@") */
  function read_fmt(f) {
    var numbers = split_fmt(f).map(parseSection),
      text = null;
    if (numbers.length > 4)
      throw new Error("cannot find right format for |" + f + "|");
    var last = numbers[numbers.length - 1];
    if (
      numbers.length === 4 ||
      last.tokens.some(function (t) {
        return t.t === "text";
      })
    ) {
      text = last;
      numbers = numbers.slice(0, -1);
    }
    var textOnly = numbers.length === 0;
    if (textOnly) numbers = [parseSection("General")];
    return {
      numbers: numbers,
      text: text || parseSection("@"),
      textOnly: textOnly,
    };
  }

  /* No section fits the number: "[>5]0" of 3 */
  var no_section = "#####";

  function numeric(v) {
    if (typeof v === "number") return isFinite(v) ? v : null;
    if (typeof v === "string" && NUMERIC_TEXT.test(v)) return Number(v);
    return null;
  }

  function choose_fmt(f, v) {
    var fmt = read_fmt(f),
      n = numeric(v);
    if (n === null) return [4, fmt.text.source];
    var hit = chooseNumberSection(fmt.numbers, n);
    return [fmt.numbers.length, hit === null ? "" : hit.section.source];
  }

  function calendar(serial, hijri) {
    var date = parse_date_code(serial, null, hijri);
    return date && { y: date.y, m: date.m, d: date.d, weekday: date.q };
  }

  function format(fmt, v, o) {
    if (o == null) o = {};
    var sfmt = "";
    switch (typeof fmt) {
      case "string":
        if (fmt == "m/d/yy" && o.dateNF) sfmt = o.dateNF;
        else sfmt = fmt;
        break;
      case "number":
        if (fmt == 14 && o.dateNF) sfmt = o.dateNF;
        else sfmt = (o.table != null ? o.table : table_fmt)[fmt];
        if (sfmt == null)
          sfmt =
            (o.table && o.table[default_map[fmt]]) ||
            table_fmt[default_map[fmt]];
        if (sfmt == null) sfmt = default_str[fmt] || "General";
        break;
    }

    var reg = /^(w|W)((0?)|(0\.0+))$/;
    if (!!sfmt.match(reg)) {
      if (isNaN(v)) {
        return v;
      }

      //var v =300101886.436;
      var acc = sfmt.slice(1);
      var isNegative = false;
      if (!isNaN(v) && Number(v) < 0) {
        isNegative = true;
        v = Math.abs(v);
      }
      var vInt = parseInt(v);

      var vlength = vInt.toString().length;
      if (vlength > 4) {
        if (vlength > 8) {
          var y = parseInt(v / 100000000);
          var w = parseInt(parseFloat(v) - (y * 100000000) / 10000);
          var q = parseFloat(v) - (y * 100000000 + w * 10000);
          if (acc != "") {
            q = numeral(q).format(acc);
          }
          v = y + "亿" + w + "万" + q;
        } else {
          var w = parseInt(v / 10000);
          var q = parseFloat(v) - w * 10000;
          if (acc != "") {
            q = numeral(q).format(acc);
          }
          v = w + "万" + q;
        }

        if (v.indexOf("亿0万0") != -1) {
          v = v.replace("0万0", "");
        } else if (v.indexOf("亿0万") != -1) {
          v = v.replace("0万", "");
        } else if (v.indexOf("万0") != -1) {
          v = v.replace("万0", "万");
        }

        if (v.indexOf("亿") != -1 && v.indexOf("万") == -1) {
          var afterYi = v.substring(v.indexOf("亿") + 1);
          if (afterYi.substring(0, 1) !== "." && afterYi != "") {
            switch ((parseInt(afterYi) + "").length) {
              case 1:
                afterYi = "000" + afterYi;
                break;
              case 2:
                afterYi = "00" + afterYi;
                break;
              case 3:
                afterYi = "0" + afterYi;
                break;
            }
            v = v.substring(0, v.indexOf("亿") + 1) + afterYi;
          }
        } else if (v.indexOf("亿") == -1 && v.indexOf("万") != -1) {
          var afterWan = v.substring(v.indexOf("万") + 1);
          if (afterWan.substring(0, 1) !== "." && afterWan != "") {
            switch ((parseInt(afterWan) + "").length) {
              case 1:
                afterWan = "000" + afterWan;
                break;
              case 2:
                afterWan = "00" + afterWan;
                break;
              case 3:
                afterWan = "0" + afterWan;
                break;
            }
            v = v.substring(0, v.indexOf("万") + 1) + afterWan;
          }
        } else if (v.indexOf("亿") != -1 && v.indexOf("万") != -1) {
          var afterYi = v.substring(v.indexOf("亿") + 1, v.indexOf("万")),
            afterWan = v.substring(v.indexOf("万") + 1);

          switch ((parseInt(afterYi) + "").length) {
            case 1:
              afterYi = "000" + afterYi;
              break;
            case 2:
              afterYi = "00" + afterYi;
              break;
            case 3:
              afterYi = "0" + afterYi;
              break;
          }
          v =
            v.substring(0, v.indexOf("亿") + 1) +
            afterYi +
            v.substring(v.indexOf("万"));

          if (afterWan.substring(0, 1) !== "." && afterWan != "") {
            switch ((parseInt(afterWan) + "").length) {
              case 1:
                afterWan = "000" + afterWan;
                break;
              case 2:
                afterWan = "00" + afterWan;
                break;
              case 3:
                afterWan = "0" + afterWan;
                break;
            }
            v = v.substring(0, v.indexOf("万") + 1) + afterWan;
          }
        }
      } else {
        if (acc != "") {
          v = numeral(v).format(acc);
        }
      }
      if (isNegative) {
        return "-" + v;
      } else {
        return v;
      }
    }

    var shown =
      typeof v === "number" && isFinite(v) ? Number(v.toPrecision(15)) : v;
    if (isgeneral(sfmt, 0) && sfmt.length === 7)
      return localize_num(general_fmt(shown, o), shown);
    if (v instanceof Date) v = datenum_local(v, o.date1904);
    if (v === "" || v == null) return "";
    var chosen = read_fmt(sfmt);
    /* "00123" in a text cell stays as it is */
    var n = typeof v === "string" && chosen.textOnly ? null : numeric(v);
    if (n === null) {
      if (typeof v === "string" && chosen.numbers[0].kind === "date") {
        var seconds = v.includes(":") ? convert_to_seconds(v) : NaN;
        if (!isNaN(seconds)) n = seconds / 86400;
      }
      if (n === null) {
        if (v === true) v = "TRUE";
        else if (v === false) v = "FALSE";
        return formatTextSection(chosen.text, "" + v);
      }
    }
    var hit = chooseNumberSection(chosen.numbers, n);
    if (hit === null) return no_section;
    if (typeof v === "string" && hit.section.kind === "general")
      return formatTextSection(hit.section, v);
    return formatNumberSection(hit.section, n, hit.signed, {
      months: months,
      days: days,
      separators: separators,
      date1904: !!o.date1904,
      general: function (x) {
        return localize_num(general_fmt(Number(x.toPrecision(15)), o), x);
      },
      calendar: calendar,
    });
  }

  /* Locale separators of formatted numbers (Excel uses the system's: "12 345,5" in cs-CZ).
     Only the separators between digits of a number change; dates and text keep theirs. */
  var separators = { decimal: ".", group: "," };
  function localize_num(out, v) {
    if (typeof v !== "number" || typeof out !== "string") return out;
    if (separators.decimal === "." && separators.group === ",") return out;
    return out.replace(/(^|\d)([.,])(?=\d)/g, function (m, d, sep) {
      return d + (sep === "," ? separators.group : separators.decimal);
    });
  }
  SSF.set_separators = function set_separators(opts) {
    separators = {
      decimal: (opts && opts.decimal) || ".",
      group: opts && typeof opts.group === "string" ? opts.group : ",",
    };
  };
  SSF.get_separators = function get_separators() {
    return { decimal: separators.decimal, group: separators.group };
  };

  function load_entry(fmt, idx) {
    if (typeof idx != "number") {
      idx = +idx || -1;
      for (var i = 0; i < 0x0188; ++i) {
        if (table_fmt[i] == undefined) {
          if (idx < 0) idx = i;
          continue;
        }
        if (table_fmt[i] == fmt) {
          idx = i;
          break;
        }
      }
      if (idx < 0) idx = 0x187;
    }
    table_fmt[idx] = fmt;
    return idx;
  }
  SSF.load = load_entry;
  SSF._table = table_fmt;
  SSF.get_table = function get_table() {
    return table_fmt;
  };
  SSF.load_table = function load_table(tbl) {
    for (var i = 0; i != 0x0188; ++i)
      if (tbl[i] !== undefined) load_entry(tbl[i], i);
  };
  SSF.init_table = init_table;
  SSF.format = format;
  SSF._choose = choose_fmt;
  /* Replace month / weekday names (e.g. for a locale). Each month entry is
     [initial, short, long]; each day entry is [short, long]. */
  SSF.set_names = function set_names(opts) {
    var i;
    if (opts && opts.months && opts.months.length === 12)
      for (i = 0; i < 12; ++i) months[i] = opts.months[i].slice();
    if (opts && opts.days && opts.days.length === 7)
      for (i = 0; i < 7; ++i) days[i] = opts.days[i].slice();
  };
  SSF.get_names = function get_names() {
    return {
      months: months.map(function (m) {
        return m.slice();
      }),
      days: days.map(function (d) {
        return d.slice();
      }),
    };
  };
};
make_ssf(SSF);

export default SSF;
