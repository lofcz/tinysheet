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

const IDENTITY = [1, 0, 0, 1, 0, 0];

function product(...matrices: number[][]) {
  const out = IDENTITY.slice();
  matrices.forEach((m) => UDOC.M.concat(out, m));
  return out;
}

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
      FromEMF._draw(genv, gst, prms, filled);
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
  while (off + 8 <= buff.length) {
    const fnm = FromEMF.K[rU32(buff, off)];
    const siz = rU32(buff, off + 4);
    if (siz < 8 || siz > buff.length - off) break;
    // offsets in a record count from its start
    const rec = buff.subarray(off, off + siz);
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
        if (!obj) break;
        if (obj.t == "b") {
          prms.fill = !obj.none;
          if (!obj.none) gst.colr = obj.clr;
        } else if (obj.t == "p") {
          prms.strk = !obj.none;
          if (!obj.none) {
            gst.lwidth = obj.wid;
            gst.COLR = obj.clr;
          }
        } else {
          prms.fnt = obj;
          gst.font = {
            ...gst.font,
            Tf: obj.nam,
            Tfs: Math.abs(obj.hgh),
            Tun: obj.und,
          };
        }
        break;
      }
      case "DELETEOBJECT":
        objects.delete(rU32(rec, 8));
        break;
      case "CREATEBRUSHINDIRECT":
        objects.set(rU32(rec, 8), {
          t: "b",
          none: rU32(rec, 12) == 1,
          clr: color(rec, 16),
        });
        break;
      case "CREATEPEN":
        objects.set(rU32(rec, 8), {
          t: "p",
          none: (rU32(rec, 12) & 15) == 5,
          wid: Math.abs(rI32(rec, 16)),
          clr: color(rec, 24),
        });
        break;
      case "EXTCREATEPEN": {
        const style = rU32(rec, 28);
        objects.set(rU32(rec, 8), {
          t: "p",
          none: (style & 15) == 5 || rU32(rec, 36) == 1,
          // cosmetic pens are one device pixel wide
          wid: (style & 0xf0000) == 0x10000 ? rU32(rec, 32) : 0,
          clr: color(rec, 40),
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
        if (weight > 500) nam += "-Bold";
        objects.set(rU32(rec, 8), {
          t: "f",
          nam,
          hgh: rI32(rec, 12),
          orn: rI32(rec, 24) / 10,
          und: rec[33],
          stk: rec[34],
        });
        break;
      }
      case "EXTTEXTOUTW": {
        const at = [rI32(rec, 36), rI32(rec, 40)];
        const start = rU32(rec, 48);
        const count = Math.min(
          rU32(rec, 44),
          Math.max(0, Math.floor((rec.length - start) / 2))
        );
        let str = "";
        for (let i = 0; i < count; i++)
          str += String.fromCharCode(rU(rec, start + i * 2));

        const { talg } = prms;
        const size = gst.font.Tfs;
        const down = (talg & 24) == 24 ? 0 : (talg & 24) == 8 ? 0 : size;
        const text = {
          ...gst,
          colr: prms.tclr,
          font: {
            ...gst.font,
            Tal: (talg & 6) == 6 ? 2 : (talg & 6) == 2 ? 1 : 0,
            Tm: product(
              [1, 0, 0, -1, 0, 0],
              [1, 0, 0, 1, 0, down],
              rotation((prms.fnt.orn * Math.PI) / 180),
              [1, 0, 0, 1, at[0], at[1]]
            ),
          },
        };
        genv.PutText(text, str, str.length * size * 0.5);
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
        gst.cpth = gst.pth;
        UDOC.G.newPath(gst);
        break;
      // these take the path: it is gone afterwards
      case "FILLPATH":
      case "STROKEPATH":
      case "STROKEANDFILLPATH": {
        const filled = fnm != "STROKEPATH";
        const stroked = fnm != "FILLPATH";
        FromEMF._draw(
          genv,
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
      case "RECTANGLE":
      case "ELLIPSE": {
        const box = FromEMF._readBox(rec, 8);
        figure(() => {
          if (fnm == "ELLIPSE") FromEMF._ellipse(gst, box);
          else {
            UDOC.G.moveTo(gst, box[0], box[1]);
            UDOC.G.lineTo(gst, box[2], box[1]);
            UDOC.G.lineTo(gst, box[2], box[3]);
            UDOC.G.lineTo(gst, box[0], box[3]);
          }
          UDOC.G.closePath(gst);
        }, true);
        break;
      }
      case "STRETCHDIBITS": {
        const image = FromEMF._readDib(rec);
        if (!image) break;
        const [x, y, w, h] = image.dest;
        genv.PutImage(
          { ...gst, ctm: product([w, 0, 0, -h, x, y + h], gst.ctm) },
          image.data,
          image.width,
          image.height
        );
        break;
      }
      default:
        break;
    }
  }
  genv.ShowPage();
  genv.Done();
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
  if (gst.pth.cmds.length == 0) return;
  if (prms.fill && needFill) genv.Fill(gst, prms.evenOdd);
  if (!prms.strk) return;
  // a width of zero is one pixel, whatever the scale
  const scale = UDOC.M.getScale(gst.ctm) || 1;
  genv.Stroke(gst.lwidth ? gst : { ...gst, lwidth: 1 / scale });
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
/** The source part of a STRETCHDIBITS bitmap as RGBA (null: not readable). */
FromEMF._readDib = function (rec: any) {
  const rI32 = FromEMF.B.readInt,
    rU32 = FromEMF.B.readUint,
    rU = FromEMF.B.readUshort;
  const info = rU32(rec, 48);
  const bits = rU32(rec, 56);
  const headerSize = rU32(rec, info);
  const stored = [rI32(rec, info + 4), rI32(rec, info + 8)];
  const depth = rU(rec, info + 14);
  const compression = rU32(rec, info + 16);
  const w = stored[0];
  // a negative height: rows from the top down
  const h = Math.abs(stored[1]);
  if (rU32(rec, 64) != 0 || compression != 0 || headerSize < 40) return null;
  if (depth != 8 && depth != 24 && depth != 32) return null;
  const stride = Math.floor((w * depth + 31) / 32) * 4;
  if (w < 1 || h < 1 || bits + stride * h > rec.length) return null;
  const x0 = Math.max(0, rI32(rec, 32)),
    y0 = Math.max(0, rI32(rec, 36));
  const width = Math.min(w - x0, rI32(rec, 40)),
    height = Math.min(h - y0, rI32(rec, 44));
  if (width < 1 || height < 1) return null;
  const palette = info + headerSize;
  const data = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y++) {
    // the source rectangle counts rows from the bottom one
    const line = y0 + height - 1 - y;
    const row = bits + (stored[1] < 0 ? h - 1 - line : line) * stride;
    for (let x = 0; x < width; x++) {
      let at = row + (x0 + x) * (depth / 8);
      if (depth == 8) at = palette + rec[at] * 4;
      const to = (y * width + x) * 4;
      data[to] = rec[at + 2];
      data[to + 1] = rec[at + 1];
      data[to + 2] = rec[at];
      // the fourth byte of a pixel is not used
      data[to + 3] = 255;
    }
  }
  const dest = [rI32(rec, 24), rI32(rec, 28), rI32(rec, 72), rI32(rec, 76)];
  return { data, width, height, dest };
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
  ctx.beginPath();
  this._setStyle(gst, ctx);
  this._draw(gst.pth, ctx);
  ctx.fill(evenOdd ? "evenodd" : "nonzero");
};
ToContext2D.prototype.Stroke = function (gst: any) {
  if (this.currPage != this.needPage) return;
  var ctx = this.ctx;
  ctx.beginPath();
  this._setStyle(gst, ctx);
  this._draw(gst.pth, ctx);
  ctx.stroke();
};
ToContext2D.prototype.PutText = function (gst: any, str: any, stw: any) {
  if (this.currPage != this.needPage) return;
  var scl = this._scale(gst.ctm);
  var ctx = this.ctx;
  this._setStyle(gst, ctx);
  ctx.save();
  var m = [1, 0, 0, -1, 0, 0];
  this._concat(m, gst.font.Tm);
  this._concat(m, gst.ctm);
  //console.log(str, m, gst);  throw "e";
  ctx.transform(m[0], m[1], m[2], m[3], m[4], m[5]);
  ctx.textAlign = ["left", "right", "center"][gst.font.Tal];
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

    ctx.save();
    var m = [1, 0, 0, 1, 0, 0];
    this._concat(m, [1 / w, 0, 0, -1 / h, 0, 1]);
    this._concat(m, gst.ctm);
    ctx.transform(m[0], m[1], m[2], m[3], m[4], m[5]);
    if (ctx.drawPixels) ctx.drawPixels(buff, w, h);
    else {
      var cnv = document.createElement("canvas"),
        cctx = cnv.getContext("2d");
      cnv.width = w;
      cnv.height = h;
      var imgd = cctx.createImageData(w, h);
      imgd.data.set(buff);
      cctx.putImageData(imgd, 0, 0);
      ctx.drawImage(cnv, 0, 0);
    }
    ctx.restore();
  }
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

  var fn = gst.font.Tf,
    ln = fn?.toLowerCase() || "";
  var p0 = ln.indexOf("bold") != -1 ? "bold " : "";
  var p1 =
    ln.indexOf("italic") != -1 || ln.indexOf("oblique") != -1 ? "italic " : "";
  ctx.font = p0 + p1 + gst.font.Tfs + 'px "' + fn + '"';
};
ToContext2D.prototype._getFill = function (colr: any, ca: any, ctx: any) {
  if (colr.typ == null) return this._colr(colr, ca);
  else {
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
