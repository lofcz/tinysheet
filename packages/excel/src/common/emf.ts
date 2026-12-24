import {
  Box,
  Budget,
  Colour,
  crop,
  DibPlace,
  hatch,
  meanColour,
  overlay,
  Pixels,
  plainResult,
  readDib,
  shadedTriangle,
  transfer,
  Transfer,
  usesSource,
} from "./emfBitmap";
import { symbolText } from "./metafileText";
import { SvgCanvas } from "./svgCanvas";

export let UDOC: any = {};

UDOC.G = {
  concat: function (p: any, r: any) {
    for (var i = 0; i < r.cmds.length; i++) p.cmds.push(r.cmds[i]);
    for (var i = 0; i < r.crds.length; i++) p.crds.push(r.crds[i]);
  },
  getBB: function (ps: any) {
    var x0 = 1e99,
      y0 = 1e99,
      x1 = -x0,
      y1 = -y0;
    for (var i = 0; i < ps.length; i += 2) {
      var x = ps[i],
        y = ps[i + 1];
      if (x < x0) x0 = x;
      else if (x > x1) x1 = x;
      if (y < y0) y0 = y;
      else if (y > y1) y1 = y;
    }
    return [x0, y0, x1, y1];
  },
  rectToPath: function (r: any) {
    return {
      cmds: ["M", "L", "L", "L", "Z"],
      crds: [r[0], r[1], r[2], r[1], r[2], r[3], r[0], r[3]],
    };
  },
  // a inside b
  insideBox: function (a: any, b: any) {
    return b[0] <= a[0] && b[1] <= a[1] && a[2] <= b[2] && a[3] <= b[3];
  },
  isBox: function (p: any, bb: any) {
    var sameCrd8 = function (pcrd: any, crds: any) {
      for (var o = 0; o < 8; o += 2) {
        var eq = true;
        for (var j = 0; j < 8; j++)
          if (Math.abs(crds[j] - pcrd[(j + o) & 7]) >= 2) {
            eq = false;
            break;
          }
        if (eq) return true;
      }
      return false;
    };
    if (p.cmds.length > 10) return false;
    var cmds = p.cmds.join(""),
      crds = p.crds;
    var sameRect = false;
    if (
      (cmds == "MLLLZ" && crds.length == 8) ||
      (cmds == "MLLLLZ" && crds.length == 10)
    ) {
      if (crds.length == 10) crds = crds.slice(0, 8);
      var x0 = bb[0],
        y0 = bb[1],
        x1 = bb[2],
        y1 = bb[3];
      if (!sameRect)
        sameRect = sameCrd8(crds, [x0, y0, x1, y0, x1, y1, x0, y1]);
      if (!sameRect)
        sameRect = sameCrd8(crds, [x0, y1, x1, y1, x1, y0, x0, y0]);
    }
    return sameRect;
  },
  boxArea: function (a: any) {
    var w = a[2] - a[0],
      h = a[3] - a[1];
    return w * h;
  },
  newPath: function (gst: any) {
    gst.pth = { cmds: [], crds: [] };
  },
  moveTo: function (gst: any, x: any, y: any) {
    var p = UDOC.M.multPoint(gst.ctm, [x, y]); //if(gst.cpos[0]==p[0] && gst.cpos[1]==p[1]) return;
    gst.pth.cmds.push("M");
    gst.pth.crds.push(p[0], p[1]);
    gst.cpos = p;
  },
  lineTo: function (gst: any, x: any, y: any) {
    var p = UDOC.M.multPoint(gst.ctm, [x, y]);
    if (gst.cpos[0] == p[0] && gst.cpos[1] == p[1]) return;
    gst.pth.cmds.push("L");
    gst.pth.crds.push(p[0], p[1]);
    gst.cpos = p;
  },
  curveTo: function (
    gst: any,
    x1: any,
    y1: any,
    x2: any,
    y2: any,
    x3: any,
    y3: any
  ) {
    var p;
    p = UDOC.M.multPoint(gst.ctm, [x1, y1]);
    x1 = p[0];
    y1 = p[1];
    p = UDOC.M.multPoint(gst.ctm, [x2, y2]);
    x2 = p[0];
    y2 = p[1];
    p = UDOC.M.multPoint(gst.ctm, [x3, y3]);
    x3 = p[0];
    y3 = p[1];
    gst.cpos = p;
    gst.pth.cmds.push("C");
    gst.pth.crds.push(x1, y1, x2, y2, x3, y3);
  },
  closePath: function (gst: any) {
    gst.pth.cmds.push("Z");
  },
  arc: function (gst: any, x: any, y: any, r: any, a0: any, a1: any, neg: any) {
    // circle from a0 counter-clock-wise to a1
    if (neg) while (a1 > a0) a1 -= 2 * Math.PI;
    else while (a1 < a0) a1 += 2 * Math.PI;
    var th = (a1 - a0) / 4;

    var x0 = Math.cos(th / 2),
      y0 = -Math.sin(th / 2);
    var x1 = (4 - x0) / 3,
      y1 = y0 == 0 ? y0 : ((1 - x0) * (3 - x0)) / (3 * y0);
    var x2 = x1,
      y2 = -y1;
    var x3 = x0,
      y3 = -y0;

    var p0 = [x0, y0],
      p1 = [x1, y1],
      p2 = [x2, y2],
      p3 = [x3, y3];

    var pth = {
      cmds: [gst.pth.cmds.length == 0 ? "M" : "L", "C", "C", "C", "C"],
      crds: [x0, y0, x1, y1, x2, y2, x3, y3],
    };

    var rot = [1, 0, 0, 1, 0, 0];
    UDOC.M.rotate(rot, -th);

    for (var i = 0; i < 3; i++) {
      p1 = UDOC.M.multPoint(rot, p1);
      p2 = UDOC.M.multPoint(rot, p2);
      p3 = UDOC.M.multPoint(rot, p3);
      pth.crds.push(p1[0], p1[1], p2[0], p2[1], p3[0], p3[1]);
    }

    var sc = [r, 0, 0, r, x, y];
    UDOC.M.rotate(rot, -a0 + th / 2);
    UDOC.M.concat(rot, sc);
    UDOC.M.multArray(rot, pth.crds);
    UDOC.M.multArray(gst.ctm, pth.crds);

    UDOC.G.concat(gst.pth, pth);
    var y: any = pth.crds.pop();
    x = pth.crds.pop();
    gst.cpos = [x, y];
  },
  toPoly: function (p: any) {
    if (p.cmds[0] != "M" || p.cmds[p.cmds.length - 1] != "Z") return null;
    for (var i = 1; i < p.cmds.length - 1; i++)
      if (p.cmds[i] != "L") return null;
    var out = [],
      cl = p.crds.length;
    if (p.crds[0] == p.crds[cl - 2] && p.crds[1] == p.crds[cl - 1]) cl -= 2;
    for (var i = 0; i < cl; i += 2) out.push([p.crds[i], p.crds[i + 1]]);
    if (UDOC.G.polyArea(p.crds) < 0) out.reverse();
    return out;
  },
  fromPoly: function (p: any) {
    var o: any = { cmds: [], crds: [] };
    for (var i = 0; i < p.length; i++) {
      o.crds.push(p[i][0], p[i][1]);
      o.cmds.push(i == 0 ? "M" : "L");
    }
    o.cmds.push("Z");
    return o;
  },
  polyArea: function (p: any) {
    if (p.length < 6) return 0;
    var l = p.length - 2;
    var sum = (p[0] - p[l]) * (p[l + 1] + p[1]);
    for (var i = 0; i < l; i += 2)
      sum += (p[i + 2] - p[i]) * (p[i + 1] + p[i + 3]);
    return -sum * 0.5;
  },
  polyClip: function (p0: any, p1: any) {
    // p0 clipped by p1
    var cp1: any, cp2: any, s: any, e: any;
    var inside = function (p: any) {
      return (
        (cp2[0] - cp1[0]) * (p[1] - cp1[1]) >
        (cp2[1] - cp1[1]) * (p[0] - cp1[0])
      );
    };
    var isc = function () {
      var dc = [cp1[0] - cp2[0], cp1[1] - cp2[1]],
        dp = [s[0] - e[0], s[1] - e[1]],
        n1 = cp1[0] * cp2[1] - cp1[1] * cp2[0],
        n2 = s[0] * e[1] - s[1] * e[0],
        n3 = 1.0 / (dc[0] * dp[1] - dc[1] * dp[0]);
      return [(n1 * dp[0] - n2 * dc[0]) * n3, (n1 * dp[1] - n2 * dc[1]) * n3];
    };
    var out = p0;
    cp1 = p1[p1.length - 1];
    for (let j in p1) {
      var cp2 = p1[j];
      var inp = out;
      out = [];
      s = inp[inp.length - 1]; //last on the input list
      for (let i in inp) {
        var e = inp[i];
        if (inside(e)) {
          if (!inside(s)) {
            out.push(isc());
          }
          out.push(e);
        } else if (inside(s)) {
          out.push(isc());
        }
        s = e;
      }
      cp1 = cp2;
    }
    return out;
  },
};
UDOC.M = {
  getScale: function (m: any) {
    return Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2]));
  },
  translate: function (m: any, x: any, y: any) {
    UDOC.M.concat(m, [1, 0, 0, 1, x, y]);
  },
  rotate: function (m: any, a: any) {
    UDOC.M.concat(m, [
      Math.cos(a),
      -Math.sin(a),
      Math.sin(a),
      Math.cos(a),
      0,
      0,
    ]);
  },
  scale: function (m: any, x: any, y: any) {
    UDOC.M.concat(m, [x, 0, 0, y, 0, 0]);
  },
  concat: function (m: any, w: any) {
    var a = m[0],
      b = m[1],
      c = m[2],
      d = m[3],
      tx = m[4],
      ty = m[5];
    m[0] = a * w[0] + b * w[2];
    m[1] = a * w[1] + b * w[3];
    m[2] = c * w[0] + d * w[2];
    m[3] = c * w[1] + d * w[3];
    m[4] = tx * w[0] + ty * w[2] + w[4];
    m[5] = tx * w[1] + ty * w[3] + w[5];
  },
  invert: function (m: any) {
    var a = m[0],
      b = m[1],
      c = m[2],
      d = m[3],
      tx = m[4],
      ty = m[5],
      adbc = a * d - b * c;
    m[0] = d / adbc;
    m[1] = -b / adbc;
    m[2] = -c / adbc;
    m[3] = a / adbc;
    m[4] = (c * ty - d * tx) / adbc;
    m[5] = (b * tx - a * ty) / adbc;
  },
  multPoint: function (m: any, p: any) {
    var x = p[0],
      y = p[1];
    return [x * m[0] + y * m[2] + m[4], x * m[1] + y * m[3] + m[5]];
  },
  multArray: function (m: any, a: any) {
    for (var i = 0; i < a.length; i += 2) {
      var x = a[i],
        y = a[i + 1];
      a[i] = x * m[0] + y * m[2] + m[4];
      a[i + 1] = x * m[1] + y * m[3] + m[5];
    }
  },
};
UDOC.C = {
  srgbGamma: function (x: any) {
    return x < 0.0031308 ? 12.92 * x : 1.055 * Math.pow(x, 1.0 / 2.4) - 0.055;
  },
  cmykToRgb: function (clr: any) {
    var c = clr[0],
      m = clr[1],
      y = clr[2],
      k = clr[3];
    // return [1-Math.min(1,c+k), 1-Math.min(1, m+k), 1-Math.min(1,y+k)];
    var r =
      255 +
      c *
        (-4.387332384609988 * c +
          54.48615194189176 * m +
          18.82290502165302 * y +
          212.25662451639585 * k +
          -285.2331026137004) +
      m *
        (1.7149763477362134 * m -
          5.6096736904047315 * y +
          -17.873870861415444 * k -
          5.497006427196366) +
      y *
        (-2.5217340131683033 * y - 21.248923337353073 * k + 17.5119270841813) +
      k * (-21.86122147463605 * k - 189.48180835922747);
    var g =
      255 +
      c *
        (8.841041422036149 * c +
          60.118027045597366 * m +
          6.871425592049007 * y +
          31.159100130055922 * k +
          -79.2970844816548) +
      m *
        (-15.310361306967817 * m +
          17.575251261109482 * y +
          131.35250912493976 * k -
          190.9453302588951) +
      y * (4.444339102852739 * y + 9.8632861493405 * k - 24.86741582555878) +
      k * (-20.737325471181034 * k - 187.80453709719578);
    var b =
      255 +
      c *
        (0.8842522430003296 * c +
          8.078677503112928 * m +
          30.89978309703729 * y -
          0.23883238689178934 * k +
          -14.183576799673286) +
      m *
        (10.49593273432072 * m +
          63.02378494754052 * y +
          50.606957656360734 * k -
          112.23884253719248) +
      y *
        (0.03296041114873217 * y +
          115.60384449646641 * k +
          -193.58209356861505) +
      k * (-22.33816807309886 * k - 180.12613974708367);

    return [
      Math.max(0, Math.min(1, r / 255)),
      Math.max(0, Math.min(1, g / 255)),
      Math.max(0, Math.min(1, b / 255)),
    ];
    //var iK = 1-c[3];
    //return [(1-c[0])*iK, (1-c[1])*iK, (1-c[2])*iK];
  },
  labToRgb: function (lab: any) {
    var k = 903.3,
      e = 0.008856,
      L = lab[0],
      a = lab[1],
      b = lab[2];
    var fy = (L + 16) / 116,
      fy3 = fy * fy * fy;
    var fz = fy - b / 200,
      fz3 = fz * fz * fz;
    var fx = a / 500 + fy,
      fx3 = fx * fx * fx;
    var zr = fz3 > e ? fz3 : (116 * fz - 16) / k;
    var yr = fy3 > e ? fy3 : (116 * fy - 16) / k;
    var xr = fx3 > e ? fx3 : (116 * fx - 16) / k;

    var X = xr * 96.72,
      Y = yr * 100,
      Z = zr * 81.427,
      xyz = [X / 100, Y / 100, Z / 100];
    var x2s = [
      3.1338561, -1.6168667, -0.4906146, -0.9787684, 1.9161415, 0.033454,
      0.0719453, -0.2289914, 1.4052427,
    ];

    var rgb = [
      x2s[0] * xyz[0] + x2s[1] * xyz[1] + x2s[2] * xyz[2],
      x2s[3] * xyz[0] + x2s[4] * xyz[1] + x2s[5] * xyz[2],
      x2s[6] * xyz[0] + x2s[7] * xyz[1] + x2s[8] * xyz[2],
    ];
    for (var i = 0; i < 3; i++)
      rgb[i] = Math.max(0, Math.min(1, UDOC.C.srgbGamma(rgb[i])));
    return rgb;
  },
};

UDOC.getState = function (crds: any): any {
  return {
    font: UDOC.getFont(),
    dd: { flat: 1 }, // device-dependent
    space: "/DeviceGray",
    // fill
    ca: 1,
    colr: [0, 0, 0],
    sspace: "/DeviceGray",
    // stroke
    CA: 1,
    COLR: [0, 0, 0],
    bmode: "/Normal",
    SA: false,
    OPM: 0,
    AIS: false,
    OP: false,
    op: false,
    SMask: "/None",
    lwidth: 1,
    lcap: 0,
    ljoin: 0,
    mlimit: 10,
    SM: 0.1,
    doff: 0,
    dash: [],
    ctm: [1, 0, 0, 1, 0, 0],
    cpos: [0, 0],
    pth: { cmds: [], crds: [] },
    cpth: crds ? UDOC.G.rectToPath(crds) : null, // clipping path
  };
};

UDOC.getFont = function () {
  return {
    Tc: 0, // character spacing
    Tw: 0, // word spacing
    Th: 100, // horizontal scale
    Tl: 0, // leading
    Tf: "Helvetica-Bold",
    Tfs: 1, // font size
    Tmode: 0, // rendering mode
    Trise: 0, // rise
    Tk: 0, // knockout
    Tal: 0, // align, 0: left, 1: right, 2: center
    Tun: 0, // 0: no, 1: underline

    Tm: [1, 0, 0, 1, 0, 0],
    Tlm: [1, 0, 0, 1, 0, 0],
    Trm: [1, 0, 0, 1, 0, 0],
  };
};

export let FromEMF: any = function () {};

type EmfState = { gst: any; prms: any; cmds: number; crds: number };

/** Saved device contexts kept; deeper ones are only counted. */
const MAX_SAVED_STATES = 4096;

/** Pixels of all the bitmaps a picture may have. */
const MAX_BITMAP_PIXELS = 4096 * 4096;

/** Clipping paths that apply together; more are not looked at. */
const MAX_CLIPS = 16;

/** A path no page reaches the end of, to cut others out of. */
const EVERYWHERE = [-1e6, -1e6, 1e6, 1e6];

type Clip = { cmds: string[]; crds: number[]; rule: "evenodd" | "nonzero" };

const IDENTITY = [1, 0, 0, 1, 0, 0];

function product(...matrices: number[][]) {
  const out = IDENTITY.slice();
  matrices.forEach((m) => UDOC.M.concat(out, m));
  return out;
}

/**
 * Parts of a cell in letter sizes, as Arial and Times New Roman have them:
 * above the line, and the whole cell.
 */
const ASCENT = 0.9;
const CELL = 1.1;

/** A font's height: of its letters (negative), its cells, or the usual one. */
function letterSize(height: number, ctm: number[]) {
  if (height) return height < 0 ? -height : height / CELL;
  return 12 / (UDOC.M.getScale(ctm) || 1);
}

/** Dash, dot, dash-dot and dash-dot-dot in pen widths. */
const DASHES: Record<number, number[]> = {
  1: [3, 1],
  2: [1, 1],
  3: [3, 1, 1, 1],
  4: [3, 1, 1, 1, 1, 1],
};

const COLOR_WHITE = [1, 1, 1];
const COLOR_BLACK = [0, 0, 0];

/** Stock objects ([MS-EMF] 2.1.31): brushes, pens; fonts change nothing. */
const STOCK_OBJECTS: Record<number, any> = {
  0x80000000: { t: "b", clr: COLOR_WHITE },
  0x80000001: { t: "b", clr: [0.75, 0.75, 0.75] },
  0x80000002: { t: "b", clr: [0.5, 0.5, 0.5] },
  0x80000003: { t: "b", clr: [0.25, 0.25, 0.25] },
  0x80000004: { t: "b", clr: COLOR_BLACK },
  0x80000005: { t: "b", none: true },
  0x80000006: { t: "p", wid: 0, clr: COLOR_WHITE },
  0x80000007: { t: "p", wid: 0, clr: COLOR_BLACK },
  0x80000008: { t: "p", none: true },
  0x80000012: { t: "b", clr: COLOR_WHITE },
  0x80000013: { t: "p", wid: 0, clr: COLOR_BLACK },
};

/** Units per inch of the metric and English map modes. */
const UNITS_PER_INCH: Record<number, number> = {
  2: 254, // LOMETRIC
  3: 2540, // HIMETRIC
  4: 100, // LOENGLISH
  5: 1000, // HIENGLISH
  6: 1440, // TWIPS
};

/**
 * Plays an enhanced metafile on `genv`. The file is untrusted: every record
 * is read inside its own bytes (reads past them give zero), counts are
 * limited by the bytes that hold the items, and what is malformed or not
 * supported is passed over; playing stops at a record that has no valid size.
 */
FromEMF.Parse = function (buff: any, genv: any) {
  buff = new Uint8Array(buff);
  const rI = FromEMF.B.readShort,
    rU = FromEMF.B.readUshort,
    rI32 = FromEMF.B.readInt,
    rU32 = FromEMF.B.readUint,
    rF32 = FromEMF.B.readFloat;

  // the objects a new device context has selected: a white brush, a black
  // one-pixel pen
  let prms: any = {
    fill: true,
    strk: true,
    evenOdd: true,
    bb: [0, 0, 1, 1],
    dpi: [96, 96],
    fnt: { nam: "Arial", hgh: 25, und: false, orn: 0 },
    tclr: COLOR_BLACK,
    talg: 0,
    mode: 0,
    world: IDENTITY,
    bkclr: COLOR_WHITE,
    opaque: true,
    clockwise: false,
    clips: [] as Clip[],
    windowOrg: [0, 0],
    windowExt: null,
    viewOrg: [0, 0],
    viewExt: null,
  };
  let gst = UDOC.getState(null);
  gst.colr = COLOR_WHITE;
  gst.lwidth = 0;
  const objects = new Map<number, any>();
  const saved: EmfState[] = [];
  let savedBeyond = 0;
  let inPath = false;
  let started = false;

  const color = (r: any, p: number) => [
    r[p] / 255,
    r[p + 1] / 255,
    r[p + 2] / 255,
  ];
  const updateCtm = () => FromEMF._updateCtm(prms, gst);
  const f32 = (r: any, p: number) => {
    const v = rF32(r, p);
    return Number.isFinite(v) ? v : 0;
  };
  const bytes = (c: number[]) => c.map((v) => Math.round(v * 255)) as Colour;
  const budget: Budget = { pixels: MAX_BITMAP_PIXELS };

  // An icon is drawn in two steps, its mask and its colours. The mask waits
  // for them: together they have clean edges when they are scaled.
  let held: { state: any; pixels: Pixels } | null = null;
  const put = ({ state, pixels }: { state: any; pixels: Pixels }) =>
    genv.PutImage(state, pixels.data, pixels.width, pixels.height);
  const flush = () => {
    const waiting = held;
    held = null;
    if (waiting) put(waiting);
  };
  const page = {
    Fill: (...args: any[]) => (flush(), genv.Fill(...args)),
    Stroke: (...args: any[]) => (flush(), genv.Stroke(...args)),
    PutText: (...args: any[]) => (flush(), genv.PutText(...args)),
  };
  const image = (pixels: Pixels, ctm: number[], rop = 0xcc) => {
    const state = { ...gst, clips: prms.clips, ctm };
    const under = held;
    if (
      under &&
      (rop === 0x66 || rop === 0xee) &&
      under.pixels.width === pixels.width &&
      under.pixels.height === pixels.height &&
      under.state.clips === state.clips &&
      ctm.every((v, i) => v === under.state.ctm[i])
    ) {
      held = null;
      overlay(pixels, under.pixels);
      put({ state, pixels });
      return;
    }
    flush();
    if (rop === 0x88) held = { state, pixels };
    else put({ state, pixels });
  };
  const box = ([x, y, w, h]: Box) => ({
    cmds: ["M", "L", "L", "L", "Z"],
    crds: [
      [x, y],
      [x + w, y],
      [x + w, y + h],
      [x, y + h],
    ].flatMap((p) => UDOC.M.multPoint(gst.ctm, p)),
  });
  const fillBox = (at: Box, colr: any) =>
    page.Fill({ ...gst, clips: prms.clips, colr, pth: box(at) }, false);

  /** Puts a bitmap (or a plain colour) in its box as the operation says. */
  const blit = (
    place: DibPlace,
    from: (size: Pixels) => Box,
    to: Box,
    how: Omit<Transfer, "brush" | "mask">,
    mask?: { place: DibPlace; at: (size: Pixels) => [number, number] }
  ) => {
    const brush = bytes(gst.brush ?? gst.colr);
    if (!usesSource(how.rop) && !mask) {
      const plain = plainResult(how.rop, prms.fill ? brush : null);
      if (plain)
        fillBox(
          to,
          plain.map((v) => v / 255)
        );
      return;
    }
    const source = readDib(recNow, place, budget, prms.palette);
    if (!source) return;
    const at = from(source);
    const part = crop(source, at, to);
    if (!part) return;
    let stencil: Transfer["mask"];
    if (mask) {
      const pixels = readDib(recNow, mask.place, budget);
      if (!pixels) return;
      const [x, y] = mask.at(pixels);
      stencil = { pixels, x: x - at[0], y: y - at[1] };
    }
    const [x, y, w, h] = part.dest;
    image(
      transfer(source, part.source, { ...how, brush, mask: stencil }),
      product([w, 0, 0, -h, x, y + h], gst.ctm),
      mask || how.blend || how.key ? undefined : how.rop
    );
  };

  /** Clipping ([MS-EMF] 2.1.29): and, or, exclusive or, without, instead. */
  const clip = (mode: number, path: Omit<Clip, "rule">, evenOdd: boolean) => {
    const added: Clip = { ...path, rule: evenOdd ? "evenodd" : "nonzero" };
    const { clips } = prms;
    const both = (other: any): Clip => ({
      cmds: [...added.cmds, ...other.cmds],
      crds: [...added.crds, ...other.crds],
      rule: mode === 2 ? "nonzero" : "evenodd",
    });
    if (mode === 5) prms.clips = [added];
    else if (mode === 1) prms.clips = [...clips, added].slice(-MAX_CLIPS);
    else if (mode === 4)
      prms.clips = [...clips, both(UDOC.G.rectToPath(EVERYWHERE))].slice(
        -MAX_CLIPS
      );
    // to add to all that is not limited yet leaves it so
    else if (mode === 2)
      prms.clips = clips.length === 1 ? [both(clips[0])] : [];
    else if (mode === 3 && clips.length < 2)
      prms.clips = [both(clips[0] ?? UDOC.G.rectToPath(EVERYWHERE))];
  };
  /** The boxes of a region ([MS-EMF] 2.2.24). */
  const regionBoxes = (r: any, at: number) => {
    const count = Math.min(
      rU32(r, at + 8),
      Math.floor((r.length - at - 32) / 16)
    );
    const boxes: number[][] = [];
    for (let i = 0; i < count; i++)
      boxes.push(FromEMF._readBox(r, at + 32 + i * 16));
    return boxes;
  };
  const region = (r: any, at: number, m: number[]) =>
    boxPath(regionBoxes(r, at), m);
  /** Boxes as one path. */
  const boxPath = (boxes: number[][], m: number[]) => {
    const path: { cmds: string[]; crds: number[] } = { cmds: [], crds: [] };
    for (const b of boxes) {
      const one = UDOC.G.rectToPath(b);
      UDOC.M.multArray(m, one.crds);
      UDOC.G.concat(path, one);
    }
    return path;
  };

  const windows1252 = new TextDecoder("windows-1252");
  /** Text at a reference point: ExtTextOut and its relatives. */
  const drawText = (o: {
    at: number[];
    start: number;
    count: number;
    wide: boolean;
    options: number;
    rect: number;
    dx: number;
  }) => {
    const { options } = o;
    const wide = o.wide && !(options & 0x200);
    const size = wide ? 2 : 1;
    const count = Math.min(
      o.count,
      Math.max(0, Math.floor((recNow.length - o.start) / size))
    );
    let { clips } = prms;
    if (options & 6 && !(options & 0x100)) {
      const [l, t, r, b] = FromEMF._readBox(recNow, o.rect);
      const rect: Box = [l, t, r - l, b - t];
      if (options & 2) fillBox(rect, prms.bkclr);
      if (options & 4)
        clips = [...clips, { ...box(rect), rule: "nonzero" }].slice(-MAX_CLIPS);
    }
    // numbers of glyphs, not letters
    if (options & 0x10 || !count) return;
    let str = "";
    if (wide)
      for (let i = 0; i < count; i++)
        str += String.fromCharCode(rU(recNow, o.start + i * 2));
    else str = windows1252.decode(recNow.subarray(o.start, o.start + count));
    // not every system has this font, but the letters it stands for
    if (/^symbol$/i.test(prms.fnt.nam)) str = symbolText(str);

    const { talg } = prms;
    const em = gst.font.Tfs;
    const Tal = (talg & 6) == 6 ? 2 : (talg & 6) == 2 ? 1 : 0;
    const turn = rotation((prms.fnt.orn * Math.PI) / 180);
    let at = o.at;
    if (talg & 1) {
      // the reference point is the current position
      const back = gst.ctm.slice();
      UDOC.M.invert(back);
      const p = UDOC.M.multPoint(back, gst.cpos);
      if (p.every(Number.isFinite)) at = p;
    }
    let width = 0;
    if (o.dx && o.dx + count * 4 <= recNow.length)
      for (let i = 0; i < count; i++) width += rU32(recNow, o.dx + i * 4);
    const place = product(turn, [1, 0, 0, 1, at[0], at[1]]);
    const base = (talg & 24) == 24;
    // the reference point is on the line, or at the bottom or top of the cell
    let down = em * ASCENT;
    if (base) down = 0;
    else if ((talg & 24) == 8) down = em * (ASCENT - CELL);
    if (prms.opaque && width && !(options & 2)) {
      const left = [0, -width, -width / 2][Tal];
      const top = down - em * ASCENT;
      const ctm = gst.ctm;
      gst.ctm = product(place, ctm);
      fillBox([left, top, width, em], prms.bkclr);
      gst.ctm = ctm;
    }
    if (talg & 1 && width)
      gst.cpos = UDOC.M.multPoint(product(place, gst.ctm), [
        [width, -width, 0][Tal],
        0,
      ]);
    page.PutText(
      {
        ...gst,
        clips,
        colr: prms.tclr,
        font: {
          ...gst.font,
          Tal,
          Tm: product([1, 0, 0, -1, 0, 0], [1, 0, 0, 1, 0, down], place),
        },
      },
      str
    );
  };

  /**
   * Draws figures: into the path between BEGINPATH and ENDPATH, else at once.
   * `moves`: the figure starts at the current position and changes it.
   */
  const figure = (draw: () => void, filled: boolean, moves = false) => {
    const position = gst.cpos;
    if (inPath) {
      if (moves && needsStart()) startAtPosition();
      draw();
    } else {
      const path = gst.pth;
      UDOC.G.newPath(gst);
      if (moves) startAtPosition();
      draw();
      FromEMF._draw(page, gst, prms, filled);
      gst.pth = path;
    }
    if (!moves) gst.cpos = position;
  };
  const needsStart = () => {
    const { cmds } = gst.pth;
    return cmds.length === 0 || cmds[cmds.length - 1] === "Z";
  };
  const startAtPosition = () => {
    gst.pth.cmds.push("M");
    gst.pth.crds.push(gst.cpos[0], gst.cpos[1]);
  };

  let off = 0;
  let recNow: Uint8Array = buff;
  while (off + 8 <= buff.length) {
    const fnm = FromEMF.K[rU32(buff, off)];
    const siz = rU32(buff, off + 4);
    if (siz < 8 || siz > buff.length - off) break;
    // offsets in a record count from its start
    const rec = buff.subarray(off, off + siz);
    recNow = rec;
    off += siz;
    if (fnm == "EOF") break;

    switch (fnm) {
      case "HEADER": {
        if (started) break;
        started = true;
        prms.bb = FromEMF._readBox(rec, 8);
        const dpi = (px: number, mm: number) =>
          px > 0 && mm > 0 ? (px * 25.4) / mm : 96;
        prms.dpi = [
          dpi(rI32(rec, 72), rI32(rec, 80)),
          dpi(rI32(rec, 76), rI32(rec, 84)),
        ];
        const [x0, y0, x1, y1] = prms.bb;
        genv.StartPage(x0, y0, Math.max(1, x1 - x0), Math.max(1, y1 - y0));
        updateCtm();
        break;
      }
      case "SAVEDC":
        if (saved.length < MAX_SAVED_STATES) {
          saved.push({
            gst: { ...gst },
            prms: { ...prms },
            cmds: gst.pth.cmds.length,
            crds: gst.pth.crds.length,
          });
        } else savedBeyond += 1;
        break;
      case "RESTOREDC": {
        // the state to go back to, counted from the current one
        let back = -rI32(rec, 8);
        if (back <= 0 || back > saved.length + savedBeyond) break;
        const beyond = Math.min(back, savedBeyond);
        savedBeyond -= beyond;
        back -= beyond;
        if (back === 0) break;
        const state = saved[saved.length - back];
        saved.length -= back;
        ({ gst, prms } = state);
        // points added since belong to the restored path object too
        gst.pth.cmds.length = Math.min(gst.pth.cmds.length, state.cmds);
        gst.pth.crds.length = Math.min(gst.pth.crds.length, state.crds);
        break;
      }
      case "SETMITERLIMIT":
        gst.mlimit = rU32(rec, 8);
        break;
      case "SETPOLYFILLMODE":
        prms.evenOdd = rU32(rec, 8) !== 2;
        break;
      case "SETBKCOLOR":
        prms.bkclr = color(rec, 8);
        break;
      case "SETBKMODE":
        prms.opaque = rU32(rec, 8) == 2;
        break;
      case "SETARCDIRECTION":
        prms.clockwise = rU32(rec, 8) == 2;
        break;
      case "SETROP2":
        prms.nothing = rU32(rec, 8) == 11;
        break;
      case "CREATEPALETTE": {
        const count = Math.min(rU(rec, 14), Math.floor((rec.length - 16) / 4));
        const colours: Colour[] = [];
        for (let i = 0; i < count; i++) {
          const p = 16 + i * 4;
          colours.push([rec[p], rec[p + 1], rec[p + 2]]);
        }
        objects.set(rU32(rec, 8), { t: "c", colours });
        break;
      }
      case "SELECTPALETTE": {
        const obj = objects.get(rU32(rec, 8));
        if (obj?.t == "c") prms.palette = obj.colours;
        break;
      }
      case "SETTEXTCOLOR":
        prms.tclr = color(rec, 8);
        break;
      case "SETTEXTALIGN":
        prms.talg = rU32(rec, 8);
        break;
      case "SETMAPMODE":
        prms.mode = rU32(rec, 8);
        updateCtm();
        break;
      case "SETVIEWPORTORGEX":
        prms.viewOrg = [rI32(rec, 8), rI32(rec, 12)];
        updateCtm();
        break;
      case "SETWINDOWORGEX":
        prms.windowOrg = [rI32(rec, 8), rI32(rec, 12)];
        updateCtm();
        break;
      case "SETVIEWPORTEXTEX":
      case "SETWINDOWEXTEX": {
        const ext = [rI32(rec, 8), rI32(rec, 12)];
        if (!ext[0] || !ext[1]) break;
        prms[fnm == "SETWINDOWEXTEX" ? "windowExt" : "viewExt"] = ext;
        updateCtm();
        break;
      }
      case "SCALEVIEWPORTEXTEX":
      case "SCALEWINDOWEXTEX": {
        const key = fnm == "SCALEWINDOWEXTEX" ? "windowExt" : "viewExt";
        const by = [0, 8].map((o) => rI32(rec, 8 + o) / rI32(rec, 12 + o));
        const ext = prms[key]?.map((v: number, i: number) => v * by[i]);
        if (!ext?.every((v: number) => v && Number.isFinite(v))) break;
        prms[key] = ext;
        updateCtm();
        break;
      }
      case "SETWORLDTRANSFORM":
      case "MODIFYWORLDTRANSFORM": {
        const mat: number[] = [];
        for (let i = 0; i < 6; i++) mat.push(rF32(rec, 8 + i * 4));
        if (!mat.every(Number.isFinite)) break;
        const mode = fnm == "SETWORLDTRANSFORM" ? 4 : rU32(rec, 32);
        if (mode == 1) prms.world = IDENTITY;
        else if (mode == 2) prms.world = product(mat, prms.world);
        else if (mode == 3) prms.world = product(prms.world, mat);
        else if (mode == 4) prms.world = mat;
        updateCtm();
        break;
      }
      case "SELECTOBJECT": {
        const id = rU32(rec, 8);
        const obj = STOCK_OBJECTS[id] ?? objects.get(id);
        if (!obj || obj.t == "c") break;
        if (obj.t == "b") {
          prms.fill = !obj.none;
          if (!obj.none) {
            gst.colr = obj.tile
              ? { typ: "tile", tile: obj.tile(prms) }
              : obj.clr;
            gst.brush = obj.tile
              ? meanColour(gst.colr.tile).map((v) => v / 255)
              : obj.clr;
          }
        } else if (obj.t == "p") {
          prms.strk = !obj.none;
          if (!obj.none) {
            gst.lwidth = obj.wid;
            gst.COLR = obj.clr;
            gst.lcap = obj.cap;
            gst.ljoin = obj.join;
            gst.pattern = obj.dash;
          }
        } else {
          prms.fnt = obj;
          gst.font = {
            ...gst.font,
            Tf: obj.nam,
            Tfs: letterSize(obj.hgh, gst.ctm),
            Tun: obj.und,
            Tst: obj.stk,
            bold: obj.bold,
            italic: obj.italic,
          };
        }
        break;
      }
      case "DELETEOBJECT":
        // (a full map is built anew for each key that is deleted and added)
        if (objects.has(rU32(rec, 8))) objects.set(rU32(rec, 8), null);
        break;
      case "CREATEBRUSHINDIRECT":
        objects.set(rU32(rec, 8), {
          t: "b",
          none: rU32(rec, 12) == 1,
          clr: color(rec, 16),
          tile:
            rU32(rec, 12) == 2 && rU32(rec, 20) < 6
              ? (
                  (style: number, line: Colour) => (dc: any) =>
                    hatch(style, line, dc.opaque ? bytes(dc.bkclr) : null)
                )(rU32(rec, 20), bytes(color(rec, 16)))
              : undefined,
        });
        break;
      case "CREATEMONOBRUSH":
      case "CREATEDIBPATTERNBRUSHPT": {
        const tile = readDib(
          rec,
          {
            info: rU32(rec, 16),
            bits: rU32(rec, 24),
            bitsSize: rU32(rec, 28),
            usage: rU32(rec, 12),
          },
          budget,
          prms.palette
        );
        if (!tile) break;
        const paint = (dc: any) => {
          const data = tile.data.slice();
          const ink = bytes(dc.tclr);
          const ground = bytes(dc.bkclr);
          for (let i = 0; i < data.length; i += 4) {
            // a bitmap of two colours takes those of the text
            if (fnm == "CREATEMONOBRUSH")
              data.set(data[i] > 127 ? ground : ink, i);
            data[i + 3] = 255;
          }
          return { ...tile, data };
        };
        objects.set(rU32(rec, 8), { t: "b", tile: paint });
        break;
      }
      case "CREATEPEN": {
        const style = rU32(rec, 12) & 15;
        const wid = Math.abs(rI32(rec, 16));
        objects.set(rU32(rec, 8), {
          t: "p",
          none: style == 5,
          wid,
          clr: color(rec, 24),
          cap: 1,
          join: 1,
          // wide pens of this kind are never dashed
          dash: wid <= 1 ? DASHES[style] : undefined,
        });
        break;
      }
      case "EXTCREATEPEN": {
        const style = rU32(rec, 28);
        objects.set(rU32(rec, 8), {
          t: "p",
          none: (style & 15) == 5 || rU32(rec, 36) == 1,
          // cosmetic pens are one device pixel wide
          wid: (style & 0xf0000) == 0x10000 ? rU32(rec, 32) : 0,
          clr: color(rec, 40),
          cap: [1, 2, 0][(style >> 8) & 15] ?? 1,
          join: [1, 2, 0][(style >> 12) & 15] ?? 1,
          dash: DASHES[style & 15],
        });
        break;
      }
      case "EXTCREATEFONTINDIRECTW": {
        const weight = rU32(rec, 28);
        let nam = "";
        for (let i = 0; i < 32; i++) {
          const code = rU(rec, 40 + i * 2);
          if (code == 0) break;
          nam += String.fromCharCode(code);
        }
        objects.set(rU32(rec, 8), {
          t: "f",
          nam,
          bold: weight > 500,
          italic: !!rec[32],
          hgh: rI32(rec, 12),
          orn: rI32(rec, 24) / 10,
          und: rec[33],
          stk: rec[34],
        });
        break;
      }
      case "EXTTEXTOUTA":
      case "EXTTEXTOUTW":
        drawText({
          at: [rI32(rec, 36), rI32(rec, 40)],
          start: rU32(rec, 48),
          count: rU32(rec, 44),
          wide: fnm == "EXTTEXTOUTW",
          options: rU32(rec, 52),
          rect: 56,
          dx: rU32(rec, 72),
        });
        break;
      case "POLYTEXTOUTA":
      case "POLYTEXTOUTW": {
        const count = Math.min(
          rU32(rec, 36),
          Math.floor((rec.length - 40) / 40)
        );
        for (let i = 0; i < count; i++) {
          const p = 40 + i * 40;
          drawText({
            at: [rI32(rec, p), rI32(rec, p + 4)],
            start: rU32(rec, p + 12),
            count: rU32(rec, p + 8),
            wide: fnm == "POLYTEXTOUTW",
            options: rU32(rec, p + 16),
            rect: p + 20,
            dx: rU32(rec, p + 36),
          });
        }
        break;
      }
      case "SMALLTEXTOUT": {
        const options = rU32(rec, 20);
        drawText({
          at: [rI32(rec, 8), rI32(rec, 12)],
          start: options & 0x100 ? 36 : 52,
          count: rU32(rec, 16),
          wide: true,
          options,
          rect: 36,
          dx: 0,
        });
        break;
      }
      case "BEGINPATH":
        inPath = true;
        UDOC.G.newPath(gst);
        break;
      case "ENDPATH":
        inPath = false;
        break;
      case "ABORTPATH":
        inPath = false;
        UDOC.G.newPath(gst);
        break;
      case "CLOSEFIGURE":
        if (inPath && !needsStart()) UDOC.G.closePath(gst);
        break;
      case "SELECTCLIPPATH":
        clip(rU32(rec, 8), gst.pth, prms.evenOdd);
        UDOC.G.newPath(gst);
        break;
      case "INTERSECTCLIPRECT":
      case "EXCLUDECLIPRECT": {
        const [l, t, r, b] = FromEMF._readBox(rec, 8);
        clip(
          fnm == "INTERSECTCLIPRECT" ? 1 : 4,
          box([l, t, r - l, b - t]),
          false
        );
        break;
      }
      case "EXTSELECTCLIPRGN": {
        const mode = rU32(rec, 12);
        if (rU32(rec, 8) >= 32)
          // regions are in device units
          clip(
            mode,
            region(rec, 16, [1, 0, 0, 1, -prms.bb[0], -prms.bb[1]]),
            false
          );
        else if (mode == 5) prms.clips = [];
        break;
      }
      case "OFFSETCLIPRGN": {
        const [a, b, c, d] = gst.ctm;
        const [x, y] = [rI32(rec, 8), rI32(rec, 12)];
        prms.clips = prms.clips.map((c0: Clip) => ({
          ...c0,
          crds: c0.crds.map(
            (v, i) => v + (i & 1 ? x * b + y * d : x * a + y * c)
          ),
        }));
        break;
      }
      case "FILLRGN":
      case "PAINTRGN": {
        const own = fnm == "FILLRGN" ? objects.get(rU32(rec, 28)) : null;
        if (own ? own.none : !prms.fill) break;
        const colr = own?.tile
          ? { typ: "tile", tile: own.tile(prms) }
          : (own?.clr ?? gst.colr);
        const pth = region(rec, own ? 32 : 28, gst.ctm);
        page.Fill({ ...gst, clips: prms.clips, colr, pth }, false);
        break;
      }
      case "FRAMERGN": {
        const own = objects.get(rU32(rec, 28));
        if (own?.t != "b" || own.none) break;
        const [w, h] = [rI32(rec, 32), rI32(rec, 36)].map(Math.abs);
        const boxes = regionBoxes(rec, 40);
        // boxes around the outline, as much of them as is in the region
        const pth = boxPath(FromEMF._outline(boxes, w, h), gst.ctm);
        const inside = boxPath(boxes, gst.ctm);
        page.Fill(
          {
            ...gst,
            clips: [...prms.clips, { ...inside, rule: "nonzero" }].slice(
              -MAX_CLIPS
            ),
            colr: own.tile ? { typ: "tile", tile: own.tile(prms) } : own.clr,
            pth,
          },
          false
        );
        break;
      }
      // these take the path: it is gone afterwards
      case "FILLPATH":
      case "STROKEPATH":
      case "STROKEANDFILLPATH": {
        const filled = fnm != "STROKEPATH";
        const stroked = fnm != "FILLPATH";
        FromEMF._draw(
          page,
          gst,
          { ...prms, strk: prms.strk && stroked },
          filled
        );
        UDOC.G.newPath(gst);
        break;
      }
      case "MOVETOEX":
        gst.cpos = UDOC.M.multPoint(gst.ctm, [rI32(rec, 8), rI32(rec, 12)]);
        if (inPath) startAtPosition();
        break;
      case "LINETO":
        figure(
          () => UDOC.G.lineTo(gst, rI32(rec, 8), rI32(rec, 12)),
          false,
          true
        );
        break;
      case "POLYGON":
      case "POLYGON16":
      case "POLYLINE":
      case "POLYLINE16":
      case "POLYLINETO":
      case "POLYLINETO16": {
        const nl = fnm.endsWith("16") ? 2 : 4;
        const closed = fnm.startsWith("POLYGON");
        const isTo = fnm.indexOf("TO") != -1;
        const count = Math.min(
          rU32(rec, 24),
          Math.floor((rec.length - 28) / (2 * nl))
        );
        if (count < 1) break;
        figure(
          () => FromEMF._drawPoly(rec, 28, count, gst, nl, closed, isTo),
          closed,
          isTo
        );
        break;
      }
      case "POLYPOLYGON":
      case "POLYPOLYGON16":
      case "POLYPOLYLINE":
      case "POLYPOLYLINE16": {
        const nl = fnm.endsWith("16") ? 2 : 4;
        const closed = fnm.startsWith("POLYPOLYGON");
        const polygons = rU32(rec, 24);
        let at = 32 + polygons * 4;
        if (at > rec.length) break;
        figure(() => {
          for (let i = 0; i < polygons; i++) {
            const count = Math.min(
              rU32(rec, 32 + i * 4),
              Math.floor((rec.length - at) / (2 * nl))
            );
            if (count < 1) continue;
            at = FromEMF._drawPoly(rec, at, count, gst, nl, closed, false);
          }
        }, closed);
        break;
      }
      case "POLYBEZIER":
      case "POLYBEZIER16":
      case "POLYBEZIERTO":
      case "POLYBEZIERTO16": {
        const nl = fnm.endsWith("16") ? 2 : 4;
        const read = nl == 2 ? rI : rI32;
        const isTo = fnm.indexOf("TO") != -1;
        const count = Math.min(
          rU32(rec, 24),
          Math.floor((rec.length - 28) / (2 * nl))
        );
        const at = (i: number) => read(rec, 28 + i * nl);
        figure(
          () => {
            let first = 0;
            if (!isTo) {
              UDOC.G.moveTo(gst, at(0), at(1));
              first = 1;
            }
            for (let i = first; i + 3 <= count; i += 3) {
              const c = i * 2;
              UDOC.G.curveTo(
                gst,
                at(c),
                at(c + 1),
                at(c + 2),
                at(c + 3),
                at(c + 4),
                at(c + 5)
              );
            }
          },
          false,
          isTo
        );
        break;
      }
      case "POLYDRAW":
      case "POLYDRAW16": {
        const nl = fnm.endsWith("16") ? 2 : 4;
        const read = nl == 2 ? rI : rI32;
        const count = Math.min(
          rU32(rec, 24),
          Math.floor((rec.length - 28) / (2 * nl + 1))
        );
        const at = (i: number) => read(rec, 28 + i * nl);
        const types = 28 + count * 2 * nl;
        figure(
          () => {
            for (let i = 0; i < count; i++) {
              const type = rec[types + i];
              let c = i * 2;
              if ((type & 6) == 6) UDOC.G.moveTo(gst, at(c), at(c + 1));
              else if ((type & 6) == 2) UDOC.G.lineTo(gst, at(c), at(c + 1));
              else if ((type & 6) == 4 && i + 2 < count) {
                UDOC.G.curveTo(
                  gst,
                  at(c),
                  at(c + 1),
                  at(c + 2),
                  at(c + 3),
                  at(c + 4),
                  at(c + 5)
                );
                i += 2;
              }
              if (rec[types + i] & 1) UDOC.G.closePath(gst);
            }
          },
          false,
          true
        );
        break;
      }
      case "RECTANGLE":
      case "ELLIPSE": {
        const b = FromEMF._readBox(rec, 8);
        figure(() => {
          if (fnm == "ELLIPSE") FromEMF._ellipse(gst, b);
          else {
            UDOC.G.moveTo(gst, b[0], b[1]);
            UDOC.G.lineTo(gst, b[2], b[1]);
            UDOC.G.lineTo(gst, b[2], b[3]);
            UDOC.G.lineTo(gst, b[0], b[3]);
          }
          UDOC.G.closePath(gst);
        }, true);
        break;
      }
      case "ROUNDRECT": {
        const [l, t, r, b] = FromEMF._readBox(rec, 8);
        const rx = Math.min(Math.abs(rI32(rec, 24)), Math.abs(r - l)) / 2;
        const ry = Math.min(Math.abs(rI32(rec, 28)), Math.abs(b - t)) / 2;
        const [x0, x1] = [Math.min(l, r), Math.max(l, r)];
        const [y0, y1] = [Math.min(t, b), Math.max(t, b)];
        figure(() => {
          const quarter = Math.PI / 2;
          (
            [
              [x1 - rx, y0 + ry, -quarter],
              [x1 - rx, y1 - ry, 0],
              [x0 + rx, y1 - ry, quarter],
              [x0 + rx, y0 + ry, 2 * quarter],
            ] as const
          ).forEach(([x, y, from], i) => {
            const start = [x + rx * Math.cos(from), y + ry * Math.sin(from)];
            if (i) UDOC.G.lineTo(gst, start[0], start[1]);
            else UDOC.G.moveTo(gst, start[0], start[1]);
            FromEMF._arc(gst, x, y, rx, ry, from, quarter);
          });
          UDOC.G.closePath(gst);
        }, true);
        break;
      }
      case "ARC":
      case "ARCTO":
      case "CHORD":
      case "PIE":
      case "ANGLEARC": {
        const m = gst.ctm;
        // angles run as seen on the page, whatever way its axes point
        const flip = m[0] * m[3] - m[1] * m[2] < 0 ? -1 : 1;
        let arc: number[];
        if (fnm == "ANGLEARC") {
          const r = rU32(rec, 16);
          const radians = (p: number) => (-f32(rec, p) * flip * Math.PI) / 180;
          arc = [rI32(rec, 8), rI32(rec, 12), r, r, radians(20), radians(24)];
        } else {
          const [l, t, r, b] = FromEMF._readBox(rec, 8);
          const [x, y] = [(l + r) / 2, (t + b) / 2];
          const [rx, ry] = [Math.abs(r - l) / 2, Math.abs(b - t) / 2];
          if (!rx || !ry) break;
          const angle = (p: number) =>
            Math.atan2((rI32(rec, p + 4) - y) / ry, (rI32(rec, p) - x) / rx);
          const way = (prms.clockwise ? 1 : -1) * flip;
          let sweep = (angle(32) - angle(24)) * way;
          if (sweep <= 0) sweep += 2 * Math.PI;
          arc = [x, y, rx, ry, angle(24), sweep * way];
        }
        const [x, y, rx, ry, from, sweep] = arc;
        const joined = fnm == "ARCTO" || fnm == "ANGLEARC";
        const closed = fnm == "CHORD" || fnm == "PIE";
        figure(
          () => {
            const start = [x + rx * Math.cos(from), y + ry * Math.sin(from)];
            if (joined) UDOC.G.lineTo(gst, start[0], start[1]);
            else UDOC.G.moveTo(gst, start[0], start[1]);
            FromEMF._arc(gst, x, y, rx, ry, from, sweep);
            if (fnm == "PIE") UDOC.G.lineTo(gst, x, y);
            if (closed) UDOC.G.closePath(gst);
          },
          closed,
          joined
        );
        break;
      }
      case "SETPIXELV": {
        const [x, y] = UDOC.M.multPoint(gst.ctm, [rI32(rec, 8), rI32(rec, 12)]);
        page.Fill(
          {
            ...gst,
            clips: prms.clips,
            colr: color(rec, 16),
            pth: UDOC.G.rectToPath([x, y, x + 1, y + 1]),
          },
          false
        );
        break;
      }
      case "STRETCHDIBITS":
        blit(
          FromEMF._dib(rec, 48, rU32(rec, 64)),
          // the source rectangle counts rows from the bottom one
          (size) => [
            rI32(rec, 32),
            size.height - rI32(rec, 36) - rI32(rec, 44),
            rI32(rec, 40),
            rI32(rec, 44),
          ],
          [rI32(rec, 24), rI32(rec, 28), rI32(rec, 72), rI32(rec, 76)],
          { rop: rec[70] }
        );
        break;
      case "SETDIBITSTODEVICE": {
        // the picture keeps its size in pixels
        const m = gst.ctm;
        const sx = Math.hypot(m[0], m[1]) || 1;
        const sy = Math.hypot(m[2], m[3]) || 1;
        const [w, h] = [rI32(rec, 40), rI32(rec, 44)];
        const first = rU32(rec, 68);
        blit(
          { ...FromEMF._dib(rec, 48, rU32(rec, 64)), rows: rU32(rec, 72) },
          (size) => [
            rI32(rec, 32),
            size.height - (rI32(rec, 36) - first) - h,
            w,
            h,
          ],
          [rI32(rec, 24), rI32(rec, 28), w / sx, h / sy],
          { rop: 0xcc }
        );
        break;
      }
      case "BITBLT":
      case "STRETCHBLT":
      case "MASKBLT":
      case "ALPHABLEND":
      case "TRANSPARENTBLT": {
        const to = [24, 28, 32, 36].map((p) => rI32(rec, p)) as Box;
        const scaled = fnm != "BITBLT" && fnm != "MASKBLT";
        const from = FromEMF._sourceBox(
          rec,
          44,
          52,
          scaled ? [rI32(rec, 100), rI32(rec, 104)] : [to[2], to[3]]
        );
        const how: Omit<Transfer, "brush" | "mask"> = { rop: 0xcc };
        if (fnm == "ALPHABLEND")
          how.blend = { constant: rec[42], perPixel: rec[43] == 1 };
        else if (fnm == "TRANSPARENTBLT") how.key = [rec[40], rec[41], rec[42]];
        else how.rop = rec[42];
        const masked = fnm == "MASKBLT" && rU32(rec, 116) > 0;
        if (masked) how.background = rec[43];
        blit(
          FromEMF._dib(rec, 84, rU32(rec, 80)),
          () => from,
          to,
          how,
          masked
            ? {
                place: FromEMF._dib(rec, 112, rU32(rec, 108)),
                at: () => [rI32(rec, 100), rI32(rec, 104)],
              }
            : undefined
        );
        break;
      }
      case "PLGBLT": {
        const corner = (i: number) => [
          rI32(rec, 24 + i * 8),
          rI32(rec, 28 + i * 8),
        ];
        const [a, b, c] = [0, 1, 2].map(corner);
        const ctm = gst.ctm;
        // a unit square laid over the parallelogram
        gst.ctm = product(
          [b[0] - a[0], b[1] - a[1], c[0] - a[0], c[1] - a[1], a[0], a[1]],
          ctm
        );
        blit(
          FromEMF._dib(rec, 96, rU32(rec, 92)),
          () => FromEMF._sourceBox(rec, 48, 64, [rI32(rec, 56), rI32(rec, 60)]),
          [0, 0, 1, 1],
          { rop: 0xcc, background: 0xaa },
          rU32(rec, 128) > 0
            ? {
                place: FromEMF._dib(rec, 124, rU32(rec, 120)),
                at: () => [rI32(rec, 112), rI32(rec, 116)],
              }
            : undefined
        );
        gst.ctm = ctm;
        break;
      }
      case "GRADIENTFILL": {
        const vertices = Math.min(
          rU32(rec, 24),
          Math.floor((rec.length - 36) / 16)
        );
        const mode = rU32(rec, 32);
        const corners = mode == 2 ? 3 : 2;
        const list = 36 + vertices * 16;
        const count = Math.min(
          rU32(rec, 28),
          Math.floor((rec.length - list) / (4 * corners))
        );
        const vertex = (i: number) => {
          const p = 36 + i * 16;
          return {
            x: rI32(rec, p),
            y: rI32(rec, p + 4),
            colour: [8, 10, 12].map((o) => rU(rec, p + o) / 257),
          };
        };
        for (let i = 0; i < count; i++) {
          const of: number[] = [];
          for (let k = 0; k < corners; k++)
            of.push(rU32(rec, list + (i * corners + k) * 4));
          if (of.some((k) => k >= vertices)) continue;
          const [a, b, c] = of.map(vertex);
          if (mode == 2) {
            const side = 256;
            if (budget.pixels < side * side) break;
            budget.pixels -= side * side;
            const shaded = shadedTriangle([a, b, c], side);
            if (!shaded) continue;
            const [x, y, w, h] = shaded.box;
            image(shaded.pixels, product([w, 0, 0, -h, x, y + h], gst.ctm));
          } else
            fillBox([a.x, a.y, b.x - a.x, b.y - a.y], {
              typ: "lin",
              crds: mode == 1 ? [a.x, a.y, a.x, b.y] : [a.x, a.y, b.x, a.y],
              mat: gst.ctm,
              grad: [a, b].map((v, k) => [k, v.colour.map((n) => n / 255)]),
            });
        }
        break;
      }
      default:
        break;
    }
  }
  flush();
  genv.ShowPage();
  genv.Done();
};
/**
 * Boxes that reach `w` and `h` around the outline of a region. Its boxes do
 * not overlap, so an edge between two of them is there twice.
 */
FromEMF._outline = function (boxes: number[][], w: number, h: number) {
  const out: number[][] = [];
  [0, 1].forEach((axis) => {
    const other = 1 - axis;
    const lines = new Map<number, number[]>();
    boxes.forEach((b) =>
      [b[axis], b[axis + 2]].forEach((at) => {
        const ends = lines.get(at) ?? [];
        ends.push(b[other], b[other + 2]);
        lines.set(at, ends);
      })
    );
    lines.forEach((ends, at) => {
      ends.sort((a, b) => a - b);
      for (let i = 0; i + 1 < ends.length; i += 2) {
        if (ends[i] === ends[i + 1]) continue;
        const from = axis ? [ends[i], at] : [at, ends[i]];
        const to = axis ? [ends[i + 1], at] : [at, ends[i + 1]];
        out.push([from[0] - w, from[1] - h, to[0] + w, to[1] + h]);
      }
    });
  });
  return out;
};
FromEMF._readBox = function (buff: any, off: any) {
  var b = [];
  for (var i = 0; i < 4; i++) b[i] = FromEMF.B.readInt(buff, off + i * 4);
  return b;
};

function rotation(a: number) {
  return [Math.cos(a), -Math.sin(a), Math.sin(a), Math.cos(a), 0, 0];
}

/** World to page to device units; the picture starts at its bounds' corner. */
FromEMF._updateCtm = function (prms: any, gst: any) {
  const { bb, mode, dpi, windowOrg, windowExt, viewOrg, viewExt } = prms;
  let sx = 1;
  let sy = 1;
  if (UNITS_PER_INCH[mode]) {
    sx = dpi[0] / UNITS_PER_INCH[mode];
    sy = -dpi[1] / UNITS_PER_INCH[mode];
  } else if (mode != 1) {
    const view = viewExt ??
      (windowExt && [bb[2] - bb[0], bb[3] - bb[1]]) ?? [1, 1];
    const window = windowExt ?? [1, 1];
    sx = view[0] / window[0];
    sy = view[1] / window[1];
    if (mode == 7) {
      const s = Math.min(Math.abs(sx), Math.abs(sy));
      sx = Math.sign(sx) * s;
      sy = Math.sign(sy) * s;
    }
  }
  gst.ctm = product(
    prms.world,
    [1, 0, 0, 1, -windowOrg[0], -windowOrg[1]],
    [sx, 0, 0, sy, viewOrg[0] - bb[0], viewOrg[1] - bb[1]]
  );
};
FromEMF._draw = function (genv: any, gst: any, prms: any, needFill: any) {
  if (gst.pth.cmds.length == 0 || prms.nothing) return;
  const { clips } = prms;
  if (prms.fill && needFill) genv.Fill({ ...gst, clips }, prms.evenOdd);
  if (!prms.strk) return;
  // a width of zero is one pixel, whatever the scale
  const lwidth = gst.lwidth || 1 / (UDOC.M.getScale(gst.ctm) || 1);
  const dash = gst.pattern?.map((v: number) => v * lwidth) ?? [];
  // round ends would fill the gaps
  const lcap = dash.length ? 0 : gst.lcap;
  genv.Stroke({ ...gst, clips, lwidth, dash, lcap });
};
FromEMF._ellipse = function (gst: any, box: any) {
  const x = (box[0] + box[2]) / 2,
    y = (box[1] + box[3]) / 2,
    rx = (box[2] - box[0]) / 2,
    ry = (box[3] - box[1]) / 2;
  // control points of a quarter circle
  const k = (4 / 3) * (Math.SQRT2 - 1);
  UDOC.G.moveTo(gst, x + rx, y);
  for (let i = 0; i < 4; i++) {
    const c = [1, 0, -1, 0][i],
      s = [0, 1, 0, -1][i];
    UDOC.G.curveTo(
      gst,
      x + rx * (c - k * s),
      y + ry * (s + k * c),
      x + rx * (k * c - s),
      y + ry * (k * s + c),
      x - rx * s,
      y + ry * c
    );
  }
};
/** Where a record keeps a bitmap: offsets and sizes of header and pixels. */
FromEMF._dib = function (rec: any, at: number, usage: number): DibPlace {
  const rU32 = FromEMF.B.readUint;
  return {
    info: rU32(rec, at),
    bits: rU32(rec, at + 8),
    bitsSize: rU32(rec, at + 12),
    usage,
  };
};
/** A source rectangle in the pixels of its bitmap. */
FromEMF._sourceBox = function (
  rec: any,
  corner: number,
  transform: number,
  size: number[]
): Box {
  const m: number[] = [];
  for (let i = 0; i < 6; i++)
    m.push(FromEMF.B.readFloat(rec, transform + i * 4));
  const known = m.every(Number.isFinite) && m[0] && m[3] ? m : IDENTITY;
  const x = FromEMF.B.readInt(rec, corner);
  const y = FromEMF.B.readInt(rec, corner + 4);
  return [
    x * known[0] + known[4],
    y * known[3] + known[5],
    size[0] * known[0],
    size[1] * known[3],
  ].map(Math.round) as Box;
};
/** Part of an ellipse from its first point on; angles as y runs down. */
FromEMF._arc = function (
  gst: any,
  x: number,
  y: number,
  rx: number,
  ry: number,
  from: number,
  sweep: number
) {
  const whole = Math.max(-2 * Math.PI, Math.min(2 * Math.PI, sweep));
  const parts = Math.max(1, Math.ceil(Math.abs(whole) / (Math.PI / 2) - 1e-9));
  const step = whole / parts;
  const k = (4 / 3) * Math.tan(step / 4);
  for (let i = 0; i < parts; i++) {
    const a = from + i * step;
    const b = a + step;
    const [ca, sa, cb, sb] = [
      Math.cos(a),
      Math.sin(a),
      Math.cos(b),
      Math.sin(b),
    ];
    UDOC.G.curveTo(
      gst,
      x + rx * (ca - k * sa),
      y + ry * (sa + k * ca),
      x + rx * (cb + k * sb),
      y + ry * (sb - k * cb),
      x + rx * cb,
      y + ry * sb
    );
  }
};
FromEMF._drawPoly = function (
  buff: any,
  off: any,
  ppp: any,
  gst: any,
  nl: any,
  clos: any,
  justLine: any
) {
  var rS = nl == 2 ? FromEMF.B.readShort : FromEMF.B.readInt;
  for (var j = 0; j < ppp; j++) {
    var px = rS(buff, off);
    off += nl;
    var py = rS(buff, off);
    off += nl;
    if (j == 0 && !justLine) UDOC.G.moveTo(gst, px, py);
    else UDOC.G.lineTo(gst, px, py);
  }
  if (clos) UDOC.G.closePath(gst);
  return off;
};

FromEMF.B = {
  uint8: new Uint8Array(4),
  readShort: function (buff: any, p: any): any {
    var u8 = FromEMF.B.uint8;
    u8[0] = buff[p];
    u8[1] = buff[p + 1];
    return FromEMF.B.int16[0];
  },
  readUshort: function (buff: any, p: any): any {
    var u8 = FromEMF.B.uint8;
    u8[0] = buff[p];
    u8[1] = buff[p + 1];
    return FromEMF.B.uint16[0];
  },
  readInt: function (buff: any, p: any): any {
    var u8 = FromEMF.B.uint8;
    u8[0] = buff[p];
    u8[1] = buff[p + 1];
    u8[2] = buff[p + 2];
    u8[3] = buff[p + 3];
    return FromEMF.B.int32[0];
  },
  readUint: function (buff: any, p: any): any {
    var u8 = FromEMF.B.uint8;
    u8[0] = buff[p];
    u8[1] = buff[p + 1];
    u8[2] = buff[p + 2];
    u8[3] = buff[p + 3];
    return FromEMF.B.uint32[0];
  },
  readFloat: function (buff: any, p: any): any {
    var u8 = FromEMF.B.uint8;
    u8[0] = buff[p];
    u8[1] = buff[p + 1];
    u8[2] = buff[p + 2];
    u8[3] = buff[p + 3];
    return FromEMF.B.flot32[0];
  },
  readASCII: function (buff: any, p: any, l: any): any {
    var s = "";
    for (var i = 0; i < l; i++) s += String.fromCharCode(buff[p + i]);
    return s;
  },
};
FromEMF.B.int16 = new Int16Array(FromEMF.B.uint8.buffer);
FromEMF.B.uint16 = new Uint16Array(FromEMF.B.uint8.buffer);
FromEMF.B.int32 = new Int32Array(FromEMF.B.uint8.buffer);
FromEMF.B.uint32 = new Uint32Array(FromEMF.B.uint8.buffer);
FromEMF.B.flot32 = new Float32Array(FromEMF.B.uint8.buffer);

FromEMF.C = {
  EMR_HEADER: 0x00000001,
  EMR_POLYBEZIER: 0x00000002,
  EMR_POLYGON: 0x00000003,
  EMR_POLYLINE: 0x00000004,
  EMR_POLYBEZIERTO: 0x00000005,
  EMR_POLYLINETO: 0x00000006,
  EMR_POLYPOLYLINE: 0x00000007,
  EMR_POLYPOLYGON: 0x00000008,
  EMR_SETWINDOWEXTEX: 0x00000009,
  EMR_SETWINDOWORGEX: 0x0000000a,
  EMR_SETVIEWPORTEXTEX: 0x0000000b,
  EMR_SETVIEWPORTORGEX: 0x0000000c,
  EMR_SETBRUSHORGEX: 0x0000000d,
  EMR_EOF: 0x0000000e,
  EMR_SETPIXELV: 0x0000000f,
  EMR_SETMAPPERFLAGS: 0x00000010,
  EMR_SETMAPMODE: 0x00000011,
  EMR_SETBKMODE: 0x00000012,
  EMR_SETPOLYFILLMODE: 0x00000013,
  EMR_SETROP2: 0x00000014,
  EMR_SETSTRETCHBLTMODE: 0x00000015,
  EMR_SETTEXTALIGN: 0x00000016,
  EMR_SETCOLORADJUSTMENT: 0x00000017,
  EMR_SETTEXTCOLOR: 0x00000018,
  EMR_SETBKCOLOR: 0x00000019,
  EMR_OFFSETCLIPRGN: 0x0000001a,
  EMR_MOVETOEX: 0x0000001b,
  EMR_SETMETARGN: 0x0000001c,
  EMR_EXCLUDECLIPRECT: 0x0000001d,
  EMR_INTERSECTCLIPRECT: 0x0000001e,
  EMR_SCALEVIEWPORTEXTEX: 0x0000001f,
  EMR_SCALEWINDOWEXTEX: 0x00000020,
  EMR_SAVEDC: 0x00000021,
  EMR_RESTOREDC: 0x00000022,
  EMR_SETWORLDTRANSFORM: 0x00000023,
  EMR_MODIFYWORLDTRANSFORM: 0x00000024,
  EMR_SELECTOBJECT: 0x00000025,
  EMR_CREATEPEN: 0x00000026,
  EMR_CREATEBRUSHINDIRECT: 0x00000027,
  EMR_DELETEOBJECT: 0x00000028,
  EMR_ANGLEARC: 0x00000029,
  EMR_ELLIPSE: 0x0000002a,
  EMR_RECTANGLE: 0x0000002b,
  EMR_ROUNDRECT: 0x0000002c,
  EMR_ARC: 0x0000002d,
  EMR_CHORD: 0x0000002e,
  EMR_PIE: 0x0000002f,
  EMR_SELECTPALETTE: 0x00000030,
  EMR_CREATEPALETTE: 0x00000031,
  EMR_SETPALETTEENTRIES: 0x00000032,
  EMR_RESIZEPALETTE: 0x00000033,
  EMR_REALIZEPALETTE: 0x00000034,
  EMR_EXTFLOODFILL: 0x00000035,
  EMR_LINETO: 0x00000036,
  EMR_ARCTO: 0x00000037,
  EMR_POLYDRAW: 0x00000038,
  EMR_SETARCDIRECTION: 0x00000039,
  EMR_SETMITERLIMIT: 0x0000003a,
  EMR_BEGINPATH: 0x0000003b,
  EMR_ENDPATH: 0x0000003c,
  EMR_CLOSEFIGURE: 0x0000003d,
  EMR_FILLPATH: 0x0000003e,
  EMR_STROKEANDFILLPATH: 0x0000003f,
  EMR_STROKEPATH: 0x00000040,
  EMR_FLATTENPATH: 0x00000041,
  EMR_WIDENPATH: 0x00000042,
  EMR_SELECTCLIPPATH: 0x00000043,
  EMR_ABORTPATH: 0x00000044,
  EMR_COMMENT: 0x00000046,
  EMR_FILLRGN: 0x00000047,
  EMR_FRAMERGN: 0x00000048,
  EMR_INVERTRGN: 0x00000049,
  EMR_PAINTRGN: 0x0000004a,
  EMR_EXTSELECTCLIPRGN: 0x0000004b,
  EMR_BITBLT: 0x0000004c,
  EMR_STRETCHBLT: 0x0000004d,
  EMR_MASKBLT: 0x0000004e,
  EMR_PLGBLT: 0x0000004f,
  EMR_SETDIBITSTODEVICE: 0x00000050,
  EMR_STRETCHDIBITS: 0x00000051,
  EMR_EXTCREATEFONTINDIRECTW: 0x00000052,
  EMR_EXTTEXTOUTA: 0x00000053,
  EMR_EXTTEXTOUTW: 0x00000054,
  EMR_POLYBEZIER16: 0x00000055,
  EMR_POLYGON16: 0x00000056,
  EMR_POLYLINE16: 0x00000057,
  EMR_POLYBEZIERTO16: 0x00000058,
  EMR_POLYLINETO16: 0x00000059,
  EMR_POLYPOLYLINE16: 0x0000005a,
  EMR_POLYPOLYGON16: 0x0000005b,
  EMR_POLYDRAW16: 0x0000005c,
  EMR_CREATEMONOBRUSH: 0x0000005d,
  EMR_CREATEDIBPATTERNBRUSHPT: 0x0000005e,
  EMR_EXTCREATEPEN: 0x0000005f,
  EMR_POLYTEXTOUTA: 0x00000060,
  EMR_POLYTEXTOUTW: 0x00000061,
  EMR_SETICMMODE: 0x00000062,
  EMR_CREATECOLORSPACE: 0x00000063,
  EMR_SETCOLORSPACE: 0x00000064,
  EMR_DELETECOLORSPACE: 0x00000065,
  EMR_GLSRECORD: 0x00000066,
  EMR_GLSBOUNDEDRECORD: 0x00000067,
  EMR_PIXELFORMAT: 0x00000068,
  EMR_DRAWESCAPE: 0x00000069,
  EMR_EXTESCAPE: 0x0000006a,
  EMR_SMALLTEXTOUT: 0x0000006c,
  EMR_FORCEUFIMAPPING: 0x0000006d,
  EMR_NAMEDESCAPE: 0x0000006e,
  EMR_COLORCORRECTPALETTE: 0x0000006f,
  EMR_SETICMPROFILEA: 0x00000070,
  EMR_SETICMPROFILEW: 0x00000071,
  EMR_ALPHABLEND: 0x00000072,
  EMR_SETLAYOUT: 0x00000073,
  EMR_TRANSPARENTBLT: 0x00000074,
  EMR_GRADIENTFILL: 0x00000076,
  EMR_SETLINKEDUFIS: 0x00000077,
  EMR_SETTEXTJUSTIFICATION: 0x00000078,
  EMR_COLORMATCHTOTARGETW: 0x00000079,
  EMR_CREATECOLORSPACEW: 0x0000007a,
};
FromEMF.K = [];

// (function() {
//     var inp, out, stt;
//     inp = FromEMF.C;   out = FromEMF.K;   stt=4;
//     for(var p in inp) out[inp[p]] = p.slice(stt);
// }  )();

/** Limits of a drawn page: canvases beyond them fail in browsers. */
const MAX_PAGE_SIDE = 8192;
const MAX_PAGE_PIXELS = 4096 * 4096;
/** Steps of clipping paths taken for one picture. */
const MAX_CLIP_WORK = 2e6;

export let ToContext2D: any = function (needPage: any, scale: any) {
  this.canvas =
    typeof document === "undefined"
      ? new SvgCanvas()
      : document.createElement("canvas");
  this.ctx = this.canvas.getContext("2d");
  this.bb = null;
  this.currPage = 0;
  this.needPage = needPage;
  this.scale = scale;
  this.clips = [];
  this.clipWork = MAX_CLIP_WORK;
};
const NO_CLIPS: Clip[] = [];
/** Limits what is drawn to the paths of the state. */
ToContext2D.prototype._clip = function (gst: any) {
  const clips: Clip[] = gst.clips?.length ? gst.clips : NO_CLIPS;
  const { ctx } = this;
  if (clips === this.clips || (!clips.length && !this.clips.length)) return;
  clips.forEach((c) => (this.clipWork -= c.cmds.length + 1));
  if (this.clipWork < 0) return;
  if (this.clips.length) ctx.restore();
  if (clips.length) ctx.save();
  this.clips = clips;
  clips.forEach((c) => {
    ctx.beginPath();
    this._draw(c, ctx);
    ctx.clip(c.rule);
  });
};
ToContext2D.prototype.StartPage = function (x: any, y: any, w: any, h: any) {
  if (this.currPage != this.needPage) return;
  this.bb = [x, y, w, h];
  var scl = Math.min(
      this.scale,
      MAX_PAGE_SIDE / w,
      MAX_PAGE_SIDE / h,
      Math.sqrt(MAX_PAGE_PIXELS / (w * h))
    ),
    dpr = globalThis.devicePixelRatio || 1;
  var cnv = this.canvas,
    ctx = this.ctx;
  cnv.width = Math.max(1, Math.round(w * scl));
  cnv.height = Math.max(1, Math.round(h * scl));
  ctx.scale(scl, scl);
  cnv.setAttribute(
    "style",
    "border:1px solid; width:" +
      cnv.width / dpr +
      "px; height:" +
      cnv.height / dpr +
      "px"
  );
};
ToContext2D.prototype.Fill = function (gst: any, evenOdd: any) {
  if (this.currPage != this.needPage) return;
  var ctx = this.ctx;
  this._clip(gst);
  ctx.beginPath();
  this._setStyle(gst, ctx);
  this._draw(gst.pth, ctx);
  ctx.fill(evenOdd ? "evenodd" : "nonzero");
};
ToContext2D.prototype.Stroke = function (gst: any) {
  if (this.currPage != this.needPage) return;
  var ctx = this.ctx;
  this._clip(gst);
  ctx.beginPath();
  this._setStyle(gst, ctx);
  this._draw(gst.pth, ctx);
  ctx.stroke();
};
ToContext2D.prototype.PutText = function (gst: any, str: any) {
  if (this.currPage != this.needPage) return;
  var ctx = this.ctx;
  this._clip(gst);
  this._setStyle(gst, ctx);
  ctx.save();
  var m = [1, 0, 0, -1, 0, 0];
  this._concat(m, gst.font.Tm);
  this._concat(m, gst.ctm);
  ctx.transform(m[0], m[1], m[2], m[3], m[4], m[5]);
  ctx.textAlign = ["left", "right", "center"][gst.font.Tal];
  const { Tfs, Tun, Tst, Tal } = gst.font;
  // a canvas has no lines under or through its text
  if ((Tun || Tst) && ctx.measureText) {
    const { width } = ctx.measureText(str);
    const left = [0, -width, -width / 2][Tal];
    if (Tun) ctx.fillRect(left, Tfs * 0.1, width, Tfs * 0.06);
    if (Tst) ctx.fillRect(left, -Tfs * 0.3, width, Tfs * 0.06);
  } else
    ctx.textDecoration =
      [Tun && "underline", Tst && "line-through"].filter(Boolean).join(" ") ||
      "none";
  ctx.fillText(str, 0, 0);
  ctx.restore();
};
ToContext2D.prototype.PutImage = function (
  gst: any,
  buff: any,
  w: any,
  h: any,
  msk: any
) {
  if (this.currPage != this.needPage) return;
  var ctx = this.ctx;

  if (buff.length == w * h * 4) {
    buff = buff.slice(0);
    if (msk && msk.length == w * h * 4)
      for (var i = 0; i < buff.length; i += 4) buff[i + 3] = msk[i + 1];

    this._clip(gst);
    ctx.save();
    var m = [1, 0, 0, 1, 0, 0];
    this._concat(m, [1 / w, 0, 0, -1 / h, 0, 1]);
    this._concat(m, gst.ctm);
    ctx.transform(m[0], m[1], m[2], m[3], m[4], m[5]);
    if (ctx.drawPixels) ctx.drawPixels(buff, w, h);
    else ctx.drawImage(this._pixels(buff, w, h), 0, 0);
    ctx.restore();
  }
};
ToContext2D.prototype._pixels = function (data: any, w: number, h: number) {
  const canvas = document.createElement("canvas");
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext("2d")!;
  const image = ctx.createImageData(w, h);
  image.data.set(data);
  ctx.putImageData(image, 0, 0);
  return canvas;
};
ToContext2D.prototype.ShowPage = function () {
  this.currPage++;
};
ToContext2D.prototype.Done = function () {};

function _flt(n: any) {
  return "" + parseFloat(n.toFixed(2));
}

ToContext2D.prototype._setStyle = function (gst: any, ctx: any) {
  var scl = this._scale(gst.ctm);
  ctx.fillStyle = this._getFill(gst.colr, gst.ca, ctx);
  ctx.strokeStyle = this._getFill(gst.COLR, gst.CA, ctx);

  ctx.lineCap = ["butt", "round", "square"][gst.lcap];
  ctx.lineJoin = ["miter", "round", "bevel"][gst.ljoin];
  ctx.lineWidth = gst.lwidth * scl;
  var dsh = gst.dash.slice(0);
  for (var i = 0; i < dsh.length; i++) dsh[i] = _flt(dsh[i] * scl);
  ctx.setLineDash(dsh);
  ctx.miterLimit = gst.mlimit * scl;

  const { Tf, Tfs, bold, italic } = gst.font;
  const family = (Tf || "Arial").replace(/["\\]/g, "");
  ctx.font = `${italic ? "italic " : ""}${
    bold ? "bold " : ""
  }${Tfs}px "${family}", sans-serif`;
};
ToContext2D.prototype._getFill = function (colr: any, ca: any, ctx: any) {
  if (colr.typ == null) return this._colr(colr, ca);
  else if (colr.typ == "tile") {
    const { data, width, height } = colr.tile;
    return ctx.pixelPattern
      ? ctx.pixelPattern(data, width, height)
      : ctx.createPattern(this._pixels(data, width, height), "repeat");
  } else {
    var grd = colr,
      crd = grd.crds,
      mat = grd.mat,
      scl = this._scale(mat),
      gf;
    if (grd.typ == "lin") {
      var p0 = this._multPoint(mat, crd.slice(0, 2)),
        p1 = this._multPoint(mat, crd.slice(2));
      gf = ctx.createLinearGradient(p0[0], p0[1], p1[0], p1[1]);
    } else if (grd.typ == "rad") {
      var p0 = this._multPoint(mat, crd.slice(0, 2)),
        p1 = this._multPoint(mat, crd.slice(3));
      gf = ctx.createRadialGradient(
        p0[0],
        p0[1],
        crd[2] * scl,
        p1[0],
        p1[1],
        crd[5] * scl
      );
    }
    for (var i = 0; i < grd.grad.length; i++)
      gf.addColorStop(grd.grad[i][0], this._colr(grd.grad[i][1], ca));
    return gf;
  }
};
ToContext2D.prototype._colr = function (c: any, a: any) {
  return (
    "rgba(" +
    Math.round(c[0] * 255) +
    "," +
    Math.round(c[1] * 255) +
    "," +
    Math.round(c[2] * 255) +
    "," +
    a +
    ")"
  );
};
ToContext2D.prototype._scale = function (m: any) {
  return Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2]));
};
ToContext2D.prototype._concat = function (m: any, w: any) {
  var a = m[0],
    b = m[1],
    c = m[2],
    d = m[3],
    tx = m[4],
    ty = m[5];
  m[0] = a * w[0] + b * w[2];
  m[1] = a * w[1] + b * w[3];
  m[2] = c * w[0] + d * w[2];
  m[3] = c * w[1] + d * w[3];
  m[4] = tx * w[0] + ty * w[2] + w[4];
  m[5] = tx * w[1] + ty * w[3] + w[5];
};
((ToContext2D.prototype._multPoint = function (m: any, p: any) {
  var x = p[0],
    y = p[1];
  return [x * m[0] + y * m[2] + m[4], x * m[1] + y * m[3] + m[5]];
}),
  (ToContext2D.prototype._draw = function (path: any, ctx: any) {
    var c = 0,
      crds = path.crds;
    for (var j = 0; j < path.cmds.length; j++) {
      var cmd = path.cmds[j];
      if (cmd == "M") {
        ctx.moveTo(crds[c], crds[c + 1]);
        c += 2;
      } else if (cmd == "L") {
        ctx.lineTo(crds[c], crds[c + 1]);
        c += 2;
      } else if (cmd == "C") {
        ctx.bezierCurveTo(
          crds[c],
          crds[c + 1],
          crds[c + 2],
          crds[c + 3],
          crds[c + 4],
          crds[c + 5]
        );
        c += 6;
      } else if (cmd == "Q") {
        ctx.quadraticCurveTo(crds[c], crds[c + 1], crds[c + 2], crds[c + 3]);
        c += 4;
      } else if (cmd == "Z") {
        ctx.closePath();
      }
    }
  }));
