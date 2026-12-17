/*
@METADATA
{
  "name": "PnC Converter",
  "description": "Converts selected art to Print and Cut. Outlines text, adds bleed under the art (default 0.5 in) and puts a no-fill CutContour spot stroke on top, in place. Where several colors reach the cut edge, each color gets its own bleed: 45 degree splits at corners, and the art's own color line carried straight out along an edge. Images and gradients on the edge are extended or enlarged behind the art. Run it again on a converted sign to change the bleed.",
  "version": "1.1",
  "target": "illustrator",
  "tags": ["PnC", "print", "cut", "bleed", "CutContour", "offset", "processors"]
}
@END_METADATA
*/

#target illustrator

// ============================================================================
// SETTINGS (inches unless noted)
// ============================================================================
var PNC_BLEED_IN = 0.5;        // Default bleed
var PNC_STROKE_PT = 5;         // Cut line weight (shop standard, scaled for Large Canvas)
var PNC_INSET_IN = 0.006;      // Edge color is read this far inside the cut, so thin border lines count
var PNC_HAIR_IN = 0.06;        // Strokes thinner than this are ignored when reading the edge color
var PNC_RIM_IN = 0.06;         // Border lines thinner than this may have gaps; the gaps are bridged
var PNC_UNDERLAP_IN = 0.02;    // Multicolor bleed tucks this far under the art
var PNC_FLAT_IN = 0.002;       // Curve flattening tolerance (measuring + multicolor bleed only, never the cut)
var PNC_CORNER_DEG = 20;       // A bigger direction change than this is a corner (gets a mitered split)
var PNC_MITER = 1.5;           // Square corners stay square; anything sharper is rounded so it can't spike
var PNC_CUT_NAME = "CutContour";
var PNC_NAME_SIGN = "PnC Sign";
var PNC_NAME_BLEED = "PnC Bleed";
var PNC_NAME_CUT = "PnC Cut";
var PNC_CUT_SPOTS = /^(CutContour|CutThrough|PinMountHoles)/i;

// --- ONE Script Launcher sequence hook ---------------------------------------
var __oslStepId = $.global.__OSL_stepId || 0;
function oslSignal(status) {
    try { if (__oslStepId && $.global.__OSL_signal) { $.global.__OSL_signal(status, __oslStepId); } } catch (eOsl) {}
}

(function () {
    try {
        pncMain();
    } catch (e) {
        oslSignal("cancelled");
        alert("PnC Converter error:\n" + e.message + (e.line ? "\nLine: " + e.line : "") +
              "\n\nUse Undo to put the art back.");
    }
})();

function pncMain() {
    if (app.documents.length === 0) {
        alert("Please open a document first.");
        oslSignal("cancelled");
        return;
    }
    var doc = app.activeDocument;
    var sel = doc.selection;
    if (!sel || sel.length === 0 || sel.typename === "TextRange") {
        alert("Select the art to convert first.");
        oslSignal("cancelled");
        return;
    }

    var bleedIn = askBleed(sel.length);
    if (bleedIn === null) { oslSignal("cancelled"); return; }

    var sf = 1;
    try { if (doc.scaleFactor) { sf = doc.scaleFactor; } } catch (eSf) {}
    var IN = 72 / sf;
    var BLEED = bleedIn * IN;
    var INSET = PNC_INSET_IN * IN;
    var HAIR = PNC_HAIR_IN * IN / 2;
    var RIM = PNC_RIM_IN * IN;
    var UNDER = PNC_UNDERLAP_IN * IN;
    var FLAT = PNC_FLAT_IN * IN;
    var TOL = 0.002 * IN;
    var CORNER = PNC_CORNER_DEG * Math.PI / 180;

    var tempLayer = null;
    var offsetScale = 1;       // what the Offset Path effect really does per point asked
    var offsetWorks = true;
    var roundJoin = -1;        // Offset Path's code for round joins, found by testing
    var stats = { pieces: 0, textured: 0, textFailed: 0, oldCuts: 0, skipped: 0, thinOutline: 0, touching: 0, tight: 0 };

    // ------------------------------------------------------------------
    // Dialog
    // ------------------------------------------------------------------
    function parseInches(s) {
        s = String(s).replace(/["\s]+$/, "").replace(/^\s+/, "");
        var m = s.match(/^(?:(\d+)[\s\-]+)?(\d+)\/(\d+)$/);
        if (m) { return (m[1] ? Number(m[1]) : 0) + Number(m[2]) / Number(m[3]); }
        if (!/^\d*\.?\d+$/.test(s)) { return NaN; }
        return Number(s);
    }
    function askBleed(count) {
        var w = new Window("dialog", "PnC Converter");
        w.orientation = "column";
        w.alignChildren = "fill";
        w.add("statictext", undefined, count + " object" + (count === 1 ? "" : "s") + " selected");
        var row = w.add("group");
        row.add("statictext", undefined, "Bleed (in):");
        var fld = row.add("edittext", undefined, String(PNC_BLEED_IN));
        fld.characters = 8;
        fld.active = true;
        var btns = w.add("group");
        btns.alignment = "right";
        btns.add("button", undefined, "Cancel", { name: "cancel" });
        var ok = btns.add("button", undefined, "Convert", { name: "ok" });
        var val = null;
        ok.onClick = function () {
            var v = parseInches(fld.text);
            if (isNaN(v) || !isFinite(v) || v <= 0 || v > 12) {
                alert("Enter a bleed in inches, like 0.5 or 1/2.");
                return;
            }
            val = v;
            w.close(1);
        };
        return w.show() === 1 ? val : null;
    }

    // ------------------------------------------------------------------
    // Geometry. A "chain" is one subpath: {a:[anchors], l:[left handles], r:[right handles]}
    // ------------------------------------------------------------------
    function dist(a, b) { var x = a[0] - b[0], y = a[1] - b[1]; return Math.sqrt(x * x + y * y); }
    function unit(x, y) { var l = Math.sqrt(x * x + y * y); return l < 1e-12 ? [0, 0] : [x / l, y / l]; }
    function chainOf(p) {
        var c = { a: [], l: [], r: [] }, pp = p.pathPoints;
        for (var i = 0; i < pp.length; i++) {
            var q = pp[i], a = q.anchor, l = q.leftDirection, r = q.rightDirection;
            if (c.a.length && dist(c.a[c.a.length - 1], a) < 1e-4) {   // stacked anchors
                c.r[c.r.length - 1] = [r[0], r[1]];
                continue;
            }
            c.a.push([a[0], a[1]]); c.l.push([l[0], l[1]]); c.r.push([r[0], r[1]]);
        }
        var n = c.a.length;
        if (n > 2 && dist(c.a[0], c.a[n - 1]) < 1e-4) {
            c.l[0] = c.l[n - 1];
            c.a.pop(); c.l.pop(); c.r.pop();
        }
        return c;
    }
    function reverseChain(c) {
        var o = { a: [], l: [], r: [] };
        for (var i = c.a.length - 1; i >= 0; i--) { o.a.push(c.a[i]); o.l.push(c.r[i]); o.r.push(c.l[i]); }
        return o;
    }
    function rectChain(b) {  // b = [left, top, right, bottom]
        var pts = [[b[0], b[3]], [b[2], b[3]], [b[2], b[1]], [b[0], b[1]]];
        return { a: pts, l: pts, r: pts };
    }
    function bez(p, q, r, s, t) {
        var m = 1 - t, a = m * m * m, b = 3 * m * m * t, c = 3 * m * t * t, d = t * t * t;
        return [a * p[0] + b * q[0] + c * r[0] + d * s[0], a * p[1] + b * q[1] + c * r[1] + d * s[1]];
    }
    // Closed (or open) polyline; .corner[i] marks real corners
    function flatten(c, open, tol) {
        var pts = [], corner = [], n = c.a.length;
        for (var i = 0; i < n; i++) {
            var j = (i + 1) % n, h = (i + n - 1) % n;
            var p = c.a[i], q = c.r[i], r = c.l[j], s = c.a[j];
            var out = dist(p, q) > 1e-4 ? q : (dist(p, r) > 1e-4 ? r : s);
            var inn = dist(p, c.l[i]) > 1e-4 ? c.l[i] : (dist(p, c.r[h]) > 1e-4 ? c.r[h] : c.a[h]);
            var u = unit(p[0] - inn[0], p[1] - inn[1]), v = unit(out[0] - p[0], out[1] - p[1]);
            pts.push(p);
            corner.push(Math.abs(Math.atan2(u[0] * v[1] - u[1] * v[0], u[0] * v[0] + u[1] * v[1])) > CORNER);
            if (open && i === n - 1) { break; }
            if (dist(p, q) < 1e-4 && dist(r, s) < 1e-4) { continue; }
            var x1 = p[0] - 2 * q[0] + r[0], y1 = p[1] - 2 * q[1] + r[1];
            var x2 = q[0] - 2 * r[0] + s[0], y2 = q[1] - 2 * r[1] + s[1];
            var dd = Math.sqrt(Math.max(x1 * x1 + y1 * y1, x2 * x2 + y2 * y2));
            var k = Math.min(200, Math.ceil(Math.sqrt(0.75 * dd / (tol || FLAT))));
            for (var z = 1; z < k; z++) { pts.push(bez(p, q, r, s, z / k)); corner.push(false); }
        }
        return { pts: pts, corner: corner, bb: boxOf(pts) };
    }
    function boxOf(pts) {  // [minX, minY, maxX, maxY]
        var b = [Infinity, Infinity, -Infinity, -Infinity];
        for (var i = 0; i < pts.length; i++) {
            var p = pts[i];
            if (p[0] < b[0]) { b[0] = p[0]; }
            if (p[1] < b[1]) { b[1] = p[1]; }
            if (p[0] > b[2]) { b[2] = p[0]; }
            if (p[1] > b[3]) { b[3] = p[1]; }
        }
        return b;
    }
    function boxJoin(a, b) {
        return [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[2], b[2]), Math.max(a[3], b[3])];
    }
    function boxHit(a, b, pad) {
        return a[0] <= b[2] + pad && b[0] <= a[2] + pad && a[1] <= b[3] + pad && b[1] <= a[3] + pad;
    }
    function boxIn(a, b, pad) {  // a inside b
        return a[0] >= b[0] - pad && a[1] >= b[1] - pad && a[2] <= b[2] + pad && a[3] <= b[3] + pad;
    }
    function area(pts) {
        var s = 0;
        for (var i = 0, j = pts.length - 1; i < pts.length; j = i++) { s += pts[j][0] * pts[i][1] - pts[i][0] * pts[j][1]; }
        return s / 2;
    }
    function segDist(p, a, b) {
        var x = b[0] - a[0], y = b[1] - a[1], l = x * x + y * y;
        var t = l < 1e-18 ? 0 : ((p[0] - a[0]) * x + (p[1] - a[1]) * y) / l;
        if (t < 0) { t = 0; } else if (t > 1) { t = 1; }
        x = a[0] + t * x - p[0]; y = a[1] + t * y - p[1];
        return Math.sqrt(x * x + y * y);
    }
    function winding(p, pts) {
        var w = 0, x = p[0], y = p[1];
        for (var i = 0, j = pts.length - 1; i < pts.length; j = i++) {
            var a = pts[j], b = pts[i];
            if (a[1] <= y) {
                if (b[1] > y && (b[0] - a[0]) * (y - a[1]) - (x - a[0]) * (b[1] - a[1]) > 0) { w++; }
            } else if (b[1] <= y && (b[0] - a[0]) * (y - a[1]) - (x - a[0]) * (b[1] - a[1]) < 0) { w--; }
        }
        return w;
    }

    // A "shape" is a filled area: {chains, polys, eo, bb, rect}
    function makeShape(chains, evenodd) {
        var s = { chains: [], polys: [], eo: !!evenodd, bb: null, rect: false };
        for (var i = 0; i < chains.length; i++) {
            if (chains[i].a.length < 2) { continue; }
            var f = flatten(chains[i]);
            if (Math.abs(area(f.pts)) < TOL * TOL) { continue; }
            s.chains.push(chains[i]);
            s.polys.push(f);
            s.bb = s.bb ? boxJoin(s.bb, f.bb) : f.bb;
        }
        if (!s.polys.length) { return null; }
        if (s.polys.length === 1 && s.polys[0].pts.length === 4) {
            var b = s.bb;
            s.rect = Math.abs(Math.abs(area(s.polys[0].pts)) - (b[2] - b[0]) * (b[3] - b[1])) < TOL * (b[2] - b[0] + b[3] - b[1]);
        }
        return s;
    }
    function inShape(p, s) {
        if (p[0] < s.bb[0] || p[0] > s.bb[2] || p[1] < s.bb[1] || p[1] > s.bb[3]) { return false; }
        if (s.rect) { return true; }
        var w = 0;
        for (var i = 0; i < s.polys.length; i++) {
            var f = s.polys[i];
            if (p[0] < f.bb[0] || p[0] > f.bb[2] || p[1] < f.bb[1] || p[1] > f.bb[3]) { continue; }
            w += winding(p, f.pts);
        }
        return s.eo ? (w % 2 !== 0) : (w !== 0);
    }
    function edgeDist(p, polys, stopAt, open) {
        var best = Infinity;
        for (var i = 0; i < polys.length; i++) {
            var pts = polys[i].pts;
            for (var k = open ? 1 : 0; k < pts.length; k++) {
                var d = segDist(p, pts[k ? k - 1 : pts.length - 1], pts[k]);
                if (d < best) { best = d; if (best <= stopAt) { return best; } }
            }
        }
        return best;
    }
    // True when shape o lies completely inside shape s
    function contains(s, o) {
        if (!boxIn(o.bb, s.bb, TOL)) { return false; }
        if (s.rect) { return true; }
        var i, k, z;
        if (s.polys.length > 1) {
            // Subpaths may be holes: covering one would change the outline
            for (i = 0; i < s.polys.length; i++) {
                if (!boxIn(s.bb, s.polys[i].bb, TOL) && boxHit(o.bb, s.polys[i].bb, 0)) { return false; }
            }
        }
        for (i = 0; i < o.polys.length; i++) {
            var pts = o.polys[i].pts;
            for (k = 0; k < pts.length; k++) {
                var a = pts[k], b = pts[(k + 1) % pts.length];
                var n = Math.min(24, Math.max(1, Math.ceil(dist(a, b) / (0.25 * IN))));
                for (z = 0; z < n; z++) {
                    var p = [a[0] + (b[0] - a[0]) * z / n, a[1] + (b[1] - a[1]) * z / n];
                    if (!inShape(p, s) && edgeDist(p, s.polys, TOL) > TOL) { return false; }
                }
            }
        }
        return true;
    }
    function polysCross(f, g) {
        if (!boxHit(f.bb, g.bb, 0)) { return false; }
        var P = f.pts, Q = g.pts;
        for (var i = 0, h = P.length - 1; i < P.length; h = i++) {
            var a = P[h], b = P[i];
            var sb = [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[0], b[0]), Math.max(a[1], b[1])];
            if (!boxHit(sb, g.bb, 0)) { continue; }
            for (var j = 0, k = Q.length - 1; j < Q.length; k = j++) {
                var c = Q[k], d = Q[j];
                var d1 = (b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0]);
                var d2 = (b[0] - a[0]) * (d[1] - a[1]) - (b[1] - a[1]) * (d[0] - a[0]);
                if (d1 * d2 >= 0) { continue; }
                var d3 = (d[0] - c[0]) * (a[1] - c[1]) - (d[1] - c[1]) * (a[0] - c[0]);
                var d4 = (d[0] - c[0]) * (b[1] - c[1]) - (d[1] - c[1]) * (b[0] - c[0]);
                if (d3 * d4 < 0) { return true; }
            }
        }
        return false;
    }
    function needsUnite(s) {
        for (var i = 0; i < s.polys.length; i++) {
            for (var j = i + 1; j < s.polys.length; j++) {
                if (polysCross(s.polys[i], s.polys[j])) { return true; }
            }
        }
        return false;
    }

    // Splits a clean shape into pieces: one outer contour plus its holes.
    // Contours are wound so the material is always on the left.
    function toPieces(s, dropSlivers) {
        var outers = [], holes = [], i, k;
        for (i = 0; i < s.polys.length; i++) {
            var f = s.polys[i], pts = f.pts, n = pts.length, A = area(pts), bi = 0, bl = -1, per = 0;
            for (k = 0; k < n; k++) {
                var dl = dist(pts[k], pts[(k + 1) % n]);
                per += dl;
                if (dl > bl) { bl = dl; bi = k; }
            }
            if (dropSlivers && 2 * Math.abs(A) / per < 0.01 * IN) { continue; }
            var a = pts[bi], b = pts[(bi + 1) % n], u = unit(b[0] - a[0], b[1] - a[1]);
            var sg = (A > 0 ? 1 : -1) * Math.min(TOL, bl / 4), mx = (a[0] + b[0]) / 2, my = (a[1] + b[1]) / 2;
            var fin = inShape([mx - u[1] * sg, my + u[0] * sg], s), fout = inShape([mx + u[1] * sg, my - u[0] * sg], s);
            if (fin === fout) { continue; }   // not a real edge of the filled area
            var ch = ((A > 0) === fin) ? s.chains[i] : reverseChain(s.chains[i]);
            var con = { chain: ch, flat: flatten(ch, false, FLAT / 4), area: Math.abs(A), hole: !fin };
            (fin ? outers : holes).push(con);
        }
        var pieces = [];
        for (i = 0; i < outers.length; i++) { pieces.push({ contours: [outers[i]], bb: outers[i].flat.bb }); }
        for (i = 0; i < holes.length; i++) {
            var best = null, hp = holes[i].flat.pts[0];
            for (k = 0; k < pieces.length; k++) {
                var o = pieces[k].contours[0];
                if (o.area > holes[i].area && boxIn(holes[i].flat.bb, o.flat.bb, TOL) &&
                    (winding(hp, o.flat.pts) !== 0 || edgeDist(hp, [o.flat], TOL) <= TOL) &&
                    (!best || o.area < best.contours[0].area)) { best = pieces[k]; }
            }
            if (best) { best.contours.push(holes[i]); }
        }
        return pieces;
    }

    // ------------------------------------------------------------------
    // Illustrator drawing + native Offset Path / Pathfinder (shape in, shape out)
    // ------------------------------------------------------------------
    function drawChain(p, c) {
        p.setEntirePath(c.a);
        p.closed = true;
        for (var i = 0; i < c.a.length; i++) {
            if (dist(c.a[i], c.l[i]) < 1e-6 && dist(c.a[i], c.r[i]) < 1e-6) { continue; }
            var q = p.pathPoints[i];
            q.leftDirection = c.l[i];
            q.rightDirection = c.r[i];
        }
    }
    // style(pathItem) is applied to every subpath. Returns the PathItem or CompoundPathItem.
    function drawShape(parent, chains, style) {
        var p, i;
        if (chains.length === 1) {
            p = parent.pathItems.add();
            drawChain(p, chains[0]);
            style(p);
            return p;
        }
        var cp = parent.compoundPathItems.add();
        for (i = 0; i < chains.length; i++) { p = cp.pathItems.add(); drawChain(p, chains[i]); }
        for (i = 0; i < cp.pathItems.length; i++) { style(cp.pathItems[i]); }
        return cp;
    }
    function fillStyle(color) {
        return function (p) { p.stroked = false; p.filled = true; p.fillColor = color; };
    }
    function polyChain(pts) { return { a: pts, l: pts, r: pts }; }

    var black = new GrayColor();
    black.gray = 100;

    function readChains(item, out) {
        var i;
        if (item.typename === "PathItem") {
            if (!item.clipping && item.pathPoints.length > 1) { out.push(chainOf(item)); }
        } else if (item.typename === "CompoundPathItem") {
            for (i = 0; i < item.pathItems.length; i++) { readChains(item.pathItems[i], out); }
        } else if (item.typename === "GroupItem") {
            for (i = 0; i < item.pageItems.length; i++) { readChains(item.pageItems[i], out); }
        }
    }
    // Expands the selected temp item and returns its outlines
    function harvest() {
        app.executeMenuCommand("expandStyle");
        var out = [], s = doc.selection, i;
        for (i = 0; i < s.length; i++) { readChains(s[i], out); }
        doc.selection = null;
        for (i = tempLayer.pageItems.length - 1; i >= 0; i--) { tempLayer.pageItems[i].remove(); }
        return out;
    }
    function pathfinder(cmd, shapes) {
        var g = tempLayer.groupItems.add();
        for (var i = 0; i < shapes.length; i++) {
            (function (s) {
                var chains = s.chains;
                if (!s.raw && !needsUnite(s)) {   // wind holes opposite to their outer so either fill rule keeps them
                    chains = [];
                    var pcs = toPieces(s, false);
                    for (var k = 0; k < pcs.length; k++) { chains = chains.concat(chainsOf(pcs[k])); }
                    if (!chains.length) { chains = s.chains; }
                }
                drawShape(g, chains, function (p) { fillStyle(black)(p); p.evenodd = s.eo; });
            })(shapes[i]);
        }
        doc.selection = null;
        g.selected = true;
        app.executeMenuCommand(cmd);
        return makeShape(harvest(), true);
    }
    function nativeOffset(chains, d, join) {
        var it = drawShape(tempLayer, chains, fillStyle(black));
        it.applyEffect('<LiveEffect name="Adobe Offset Path"><Dict data="R mlim ' + PNC_MITER +
                       ' R ofst ' + (d / offsetScale) + ' I jntp ' + join + ' "/></LiveEffect>');
        doc.selection = null;
        it.selected = true;
        return harvest();
    }
    // Offset a test square to prove the effect runs and to catch Large Canvas scaling
    function calibrateOffset() {
        try {
            var want = 0.5 * IN, b = null;
            var sq = [rectChain([0, 2 * IN, 2 * IN, 0])], i, j;
            var c = nativeOffset(sq, want, 2);
            for (i = 0; i < c.length; i++) { var q = boxOf(c[i].a); b = b ? boxJoin(b, q) : q; }
            var got = b ? (b[2] - b[0] - 2 * IN) / 2 : 0;
            if (got < want * 0.01) { offsetWorks = false; return; }
            offsetScale = got / want;
            if (Math.abs(offsetScale - 1) < 0.005) { offsetScale = 1; }
            // Round joins are the ones that reach exactly one offset past a corner, diagonally
            for (j = 0; j < 2 && roundJoin < 0; j++) {
                c = nativeOffset(sq, want, j);
                var far = 0;
                for (i = 0; i < c.length; i++) {
                    var f = flatten(c[i]).pts;
                    for (var k = 0; k < f.length; k++) { far = Math.max(far, (f[k][0] + f[k][1] - 4 * IN) / Math.SQRT2); }
                }
                if (Math.abs(far / want - 1) < 0.04) { roundJoin = j; }
            }
        } catch (e) { offsetWorks = false; }
    }

    // ------------------------------------------------------------------
    // Reading the art
    // ------------------------------------------------------------------
    function spotName(c) { return c && c.typename === "SpotColor" ? c.spot.name : ""; }
    function r3(v) { return Math.round(v); }   // traced art is full of 0.1% color differences
    function colorKey(c) {   // null = not a flat color
        switch (c.typename) {
            case "CMYKColor": return "C" + [r3(c.cyan), r3(c.magenta), r3(c.yellow), r3(c.black)].join(",");
            case "RGBColor": return "R" + [r3(c.red), r3(c.green), r3(c.blue)].join(",");
            case "GrayColor": return "G" + r3(c.gray);
            case "LabColor": return "L" + [r3(c.l), r3(c.a), r3(c.b)].join(",");
            case "SpotColor": return "S" + c.spot.name + "|" + r3(c.tint);
        }
        return null;
    }
    function outlineText(item) {
        var i, kids;
        if (item.typename === "TextFrame") {
            try { return item.createOutline(); } catch (e) { stats.textFailed++; return item; }
        }
        if (item.typename === "GroupItem") {
            kids = [];
            for (i = 0; i < item.pageItems.length; i++) { kids.push(item.pageItems[i]); }
            for (i = 0; i < kids.length; i++) {
                if (kids[i].typename === "TextFrame" || kids[i].typename === "GroupItem") { outlineText(kids[i]); }
            }
        }
        return item;
    }
    function removeOldPnC(item) {
        if (item.typename !== "GroupItem") { return; }
        for (var i = item.groupItems.length - 1; i >= 0; i--) {
            var g = item.groupItems[i];
            if (g.name === PNC_NAME_BLEED || g.name === PNC_NAME_CUT) { g.remove(); } else { removeOldPnC(g); }
        }
    }
    function maskOf(g) {
        for (var i = 0; i < g.pageItems.length; i++) {
            var it = g.pageItems[i];
            if (it.typename === "PathItem" && it.clipping) { return it; }
            if (it.typename === "CompoundPathItem" && it.pathItems.length && it.pathItems[0].clipping) { return it; }
        }
        return null;
    }
    var leafId = 0;
    // Top-first list of everything that prints
    function readArt(item, clips, out) {
        var i, p, chains = [];
        if (item.hidden) { return; }
        if (item.typename === "GroupItem") {
            var inner = clips, mask = item.clipped ? maskOf(item) : null;
            if (mask) {
                readMask(mask, chains);
                var ms = makeShape(chains, true);
                if (ms) { inner = clips.concat([ms]); }
            }
            for (i = 0; i < item.pageItems.length; i++) {
                if (mask && item.pageItems[i] === mask) { continue; }
                readArt(item.pageItems[i], inner, out);
            }
            return;
        }
        var leaf = { id: ++leafId, shape: null, lines: null, open: false, fill: null, stroke: null, half: 0, clips: clips, tex: null };
        if (item.typename === "PathItem" || item.typename === "CompoundPathItem") {
            p = item.typename === "PathItem" ? item : (item.pathItems.length ? item.pathItems[0] : null);
            if (!p) { stats.skipped++; return; }
            if (p.guides || p.clipping) { return; }
            var fc = p.filled ? p.fillColor : null, sc = p.stroked ? p.strokeColor : null;
            if (fc && fc.typename === "NoColor") { fc = null; }
            if (sc && (sc.typename === "NoColor" || !(p.strokeWidth > 0))) { sc = null; }
            if (sc && PNC_CUT_SPOTS.test(spotName(sc))) { stats.oldCuts++; sc = null; if (!fc) { return; } }
            if (!fc && !sc) { return; }
            readChains(item, chains);
            if (!chains.length) { return; }
            if (fc) {
                leaf.shape = makeShape(chains, p.evenodd);
                leaf.fill = fc;
                if (colorKey(fc) === null) { leaf.tex = item; }
            }
            if (sc) {
                leaf.open = !p.closed && !fc;
                leaf.lines = [];
                for (i = 0; i < chains.length; i++) { leaf.lines.push(flatten(chains[i], leaf.open)); }
                leaf.half = p.strokeWidth / 2;
                leaf.stroke = colorKey(sc) === null ? null : sc;
            }
            if (!leaf.shape && !leaf.stroke) { return; }
        } else if (item.typename === "TextFrame") {
            return;   // could not be outlined; already counted
        } else {
            // Images, meshes, symbols: use the bounding box
            leaf.shape = makeShape([rectChain(item.geometricBounds)], false);
            leaf.tex = item;
            if (!leaf.shape) { return; }
        }
        out.push(leaf);
    }
    function readMask(m, out) {
        if (m.typename === "PathItem") { out.push(chainOf(m)); return; }
        for (var i = 0; i < m.pathItems.length; i++) { out.push(chainOf(m.pathItems[i])); }
    }
    // Visible outline of a leaf once its clipping masks are applied (null = nothing left)
    function visibleShape(leaf) {
        var s = leaf.shape;
        for (var i = 0; s && i < leaf.clips.length; i++) {
            var m = leaf.clips[i];
            if (!boxHit(s.bb, m.bb, 0)) { return null; }
            if (contains(m, s)) { continue; }
            if (contains(s, m)) { s = m; continue; }
            s = pathfinder("Live Pathfinder Intersect", [s, m]);
        }
        return s;
    }
    // Topmost color at a point: {key, color, tex}
    function colorAt(p, leaves) {
        for (var i = 0; i < leaves.length; i++) {
            var f = leaves[i], ok = true, k;
            for (k = 0; k < f.clips.length; k++) { if (!inShape(p, f.clips[k])) { ok = false; break; } }
            if (!ok) { continue; }
            if (f.stroke && f.half >= HAIR) {
                for (k = 0; k < f.lines.length; k++) {
                    var b = f.lines[k].bb, h = f.half;
                    if (p[0] < b[0] - h || p[0] > b[2] + h || p[1] < b[1] - h || p[1] > b[3] + h) { continue; }
                    if (edgeDist(p, [f.lines[k]], h, f.open) <= h) { return { key: colorKey(f.stroke), color: f.stroke, tex: null }; }
                }
            }
            if (f.shape && inShape(p, f.shape)) {
                if (f.tex) { return { key: "T" + f.id, color: null, tex: f.tex }; }
                return { key: colorKey(f.fill), color: f.fill, tex: null };
            }
        }
        return null;
    }

    // ------------------------------------------------------------------
    // Outline of a set of leaves -> pieces
    // ------------------------------------------------------------------
    function silhouette(shapes) {
        var i, j, pieces = [], keep = [];
        // Anything sitting inside a plain rectangle can't change the outline
        for (i = 0; i < shapes.length; i++) {
            var hid = false;
            for (j = 0; j < shapes.length && !hid; j++) {
                if (i !== j && shapes[j].rect && boxIn(shapes[i].bb, shapes[j].bb, TOL) &&
                    !(shapes[i].rect && boxIn(shapes[j].bb, shapes[i].bb, TOL) && i < j)) { hid = true; }
            }
            if (!hid) { keep.push(shapes[i]); }
        }
        var sets = cluster(keep, function (a, b) { return boxHit(a.bb, b.bb, TOL); });
        for (i = 0; i < sets.length; i++) {
            var set = sets[i], base = null, bb = set[0].bb;
            for (j = 1; j < set.length; j++) { bb = boxJoin(bb, set[j].bb); }
            for (j = 0; j < set.length && !base; j++) {
                if (!boxIn(bb, set[j].bb, TOL)) { continue; }
                base = set[j];
                for (var k = 0; k < set.length; k++) {
                    if (k !== j && !contains(set[j], set[k])) { base = null; break; }
                }
            }
            var united = false;
            if (!base || needsUnite(base)) {
                base = pathfinder("Live Pathfinder Add", base ? [base] : set);
                united = true;
                if (!base) { throw new Error("Pathfinder Unite returned nothing, so no outline could be made."); }
            }
            pieces = pieces.concat(toPieces(base, united));
        }
        return pieces;
    }
    function cluster(list, near) {
        var group = [], i, j, k, sets = [], map = {};
        for (i = 0; i < list.length; i++) { group[i] = i; }
        for (i = 0; i < list.length; i++) {
            for (j = i + 1; j < list.length; j++) {
                if (group[i] !== group[j] && near(list[i], list[j])) {
                    var from = group[j], to = group[i];
                    for (k = 0; k < list.length; k++) { if (group[k] === from) { group[k] = to; } }
                }
            }
        }
        for (i = 0; i < list.length; i++) {
            k = "g" + group[i];
            if (!map[k]) { map[k] = []; sets.push(map[k]); }
            map[k].push(list[i]);
        }
        return sets;
    }

    // ------------------------------------------------------------------
    // Walking a contour and finding where its edge color changes
    // ------------------------------------------------------------------
    function measure(con) {
        var pts = con.flat.pts, n = pts.length, i;
        con.s = [0]; con.t = []; con.m = []; con.sharp = []; con.spiky = false;
        for (i = 0; i < n; i++) {
            var q = pts[(i + 1) % n];
            con.s.push(con.s[i] + dist(pts[i], q));
            con.t.push(unit(q[0] - pts[i][0], q[1] - pts[i][1]));
        }
        con.len = con.s[n];
        for (i = 0; i < n; i++) {   // miter vector at each vertex, 1 unit of offset
            var a = con.t[(i + n - 1) % n], b = con.t[i];
            var x = a[1] + b[1], y = -a[0] - b[0], d = 1 + a[0] * b[0] + a[1] * b[1];
            if (d < 2 / (PNC_MITER * PNC_MITER)) {
                var u = unit(x, y);
                if (u[0] === 0 && u[1] === 0) { u = [b[0], b[1]]; }
                con.m.push(u);
                con.sharp[i] = true;
                if (a[0] * b[1] - a[1] * b[0] >= 0) { con.spiky = true; }
            } else { con.m.push([x / d, y / d]); }
        }
    }
    function at(con, s) {
        s = s % con.len;
        if (s < 0) { s += con.len; }
        var lo = 0, hi = con.t.length;
        while (hi - lo > 1) { var m = (lo + hi) >> 1; if (con.s[m] <= s) { lo = m; } else { hi = m; } }
        var p = con.flat.pts[lo], t = con.t[lo], d = s - con.s[lo];
        return { p: [p[0] + t[0] * d, p[1] + t[1] * d], t: t, n: [t[1], -t[0]], i: lo };
    }
    function edgeColor(con, s, leaves) {
        var e = at(con, s), tries = [1, 0.5, 2, 0.2, 4], c;
        for (var i = 0; i < tries.length; i++) {
            c = colorAt([e.p[0] - e.n[0] * INSET * tries[i], e.p[1] - e.n[1] * INSET * tries[i]], leaves);
            if (c) { return c; }
        }
        return null;
    }
    // Returns runs: [{c, s0, s1, v0, v1}], or one {c, whole:true}
    function edgeRuns(con, leaves) {
        var step = Math.min(0.25 * IN, Math.max(0.02 * IN, con.len / 1500));
        var n = Math.max(16, Math.ceil(con.len / step)), i, k, cols = [], last = null;
        step = con.len / n;
        for (i = 0; i < n; i++) {
            cols[i] = edgeColor(con, (i + 0.5) * step, leaves);
            if (cols[i]) { last = cols[i]; }
        }
        if (!last) { return [{ c: null, whole: true }]; }
        for (i = 0; i < n; i++) { if (cols[i]) { last = cols[i]; } else { cols[i] = last; } }

        bridgeRims(con, cols, step, leaves);

        var cuts = [];
        for (i = 0; i < n; i++) {
            var A = cols[i], B = cols[(i + 1) % n];
            if (A.key === B.key) { continue; }
            var lo = (i + 0.5) * step, hi = lo + step;
            for (k = 0; k < 20; k++) {
                var mid = (lo + hi) / 2, c = edgeColor(con, mid, leaves);
                if (c && c.key === A.key) { lo = mid; } else { hi = mid; }
            }
            cuts.push(splitAt(con, (lo + hi) / 2, A, B, leaves));
        }
        if (!cuts.length) { return [{ c: cols[0], whole: true }]; }
        cuts.sort(function (a, b) { return a.s - b.s; });
        // Drop slivers left when two changes land on the same corner
        for (i = cuts.length - 1; i >= 0 && cuts.length > 1; i--) {
            var nx = cuts[(i + 1) % cuts.length], gap = (nx.s - cuts[i].s + con.len) % con.len;
            if (gap < 0.015 * IN) { cuts[i].to = nx.to; cuts.splice((i + 1) % cuts.length, 1); if (i >= cuts.length) { i = cuts.length; } }
        }
        var merged = [];
        for (i = 0; i < cuts.length; i++) {
            var pv = cuts[(i + cuts.length - 1) % cuts.length];
            if (cuts.length === 1 || pv.to.key !== cuts[i].to.key) { merged.push(cuts[i]); }
        }
        if (merged.length < 2) { return [{ c: cuts[0].to, whole: true }]; }
        var runs = [];
        for (i = 0; i < merged.length; i++) {
            var a = merged[i], b = merged[(i + 1) % merged.length];
            runs.push({ c: a.to, s0: a.s, s1: b.s > a.s ? b.s : b.s + con.len, v0: a.v, v1: b.v });
        }
        return runs;
    }
    // A border line thinner than RIM often breaks up (traced art especially). Where it
    // drops out and the color behind shows through, keep one color instead of chips.
    function bridgeRims(con, cols, step, leaves) {
        var n = cols.length, deep = [], i, k, pass;
        var any = false;
        for (i = 1; i < n && !any; i++) { any = cols[i].key !== cols[0].key; }
        if (!any) { return; }
        for (i = 0; i < n; i++) {
            var e = at(con, (i + 0.5) * step);
            var c = colorAt([e.p[0] - e.n[0] * RIM, e.p[1] - e.n[1] * RIM], leaves);
            deep[i] = c ? c.key : cols[i].key;
        }
        for (pass = 0; pass < 200; pass++) {
            // Runs of one color around the loop
            var start = 0, runs = [];
            while (start < n && cols[start].key === cols[(start + n - 1) % n].key) { start++; }
            if (start === n) { return; }
            for (i = 0; i < n; i++) {
                k = (start + i) % n;
                if (!runs.length || runs[runs.length - 1].c.key !== cols[k].key) { runs.push({ c: cols[k], at: k, len: 0, behind: {} }); }
                var r = runs[runs.length - 1];
                r.len++;
                r.behind[deep[k]] = (r.behind[deep[k]] || 0) + 1;
            }
            // How much of the loop each color covers, and what is mostly behind each run
            var total = {}, best = null;
            for (i = 0; i < runs.length; i++) {
                total[runs[i].c.key] = (total[runs[i].c.key] || 0) + runs[i].len;
                var top = 0;
                for (k in runs[i].behind) { if (runs[i].behind[k] > top) { top = runs[i].behind[k]; runs[i].back = k; } }
            }
            for (i = 0; i < runs.length; i++) {
                var sides = [runs[(i + runs.length - 1) % runs.length], runs[(i + 1) % runs.length]];
                for (k = 0; k < 2; k++) {
                    var me = runs[i], nb = sides[k], to = null;
                    if (total[me.c.key] >= total[nb.c.key]) { continue; }
                    if (nb.back === me.c.key) { to = nb.c; }                                // gap in the neighbor's border line
                    else if (me.back !== me.c.key && me.back === nb.c.key) { to = nb.c; }   // leftover scrap of a border line
                    if (to && (!best || me.len < best.run.len)) { best = { run: me, to: to }; }
                }
            }
            if (!best) { return; }
            for (i = 0; i < best.run.len; i++) { cols[(best.run.at + i) % n] = best.to; }
        }
    }
    // Where and at what angle the bleed splits between color A (before) and B (after)
    function splitAt(con, s, A, B, leaves) {
        var i, n = con.t.length, best = -1, bd = 0.09 * IN;
        for (i = 0; i < n; i++) {
            if (!con.flat.corner[i]) { continue; }
            var d = Math.abs(con.s[i] - s);
            d = Math.min(d, Math.abs(con.len - d));
            if (d < bd) { bd = d; best = i; }
        }
        if (best >= 0) { return { s: con.s[best], v: con.m[best], to: B }; }   // corner: miter (45 on a square corner)

        // Along an edge: follow the art's own color line outward
        var e = at(con, s), deep = Math.max(BLEED / 2, INSET * 4), slope = 0;
        function look(x) {
            return colorAt([e.p[0] + e.t[0] * x - e.n[0] * deep, e.p[1] + e.t[1] * x - e.n[1] * deep], leaves);
        }
        var lo = -deep, hi = deep, a = look(lo), b = look(hi);
        if (a && b && a.key === A.key && b.key === B.key) {
            for (i = 0; i < 20; i++) {
                var mid = (lo + hi) / 2, c = look(mid);
                if (c && c.key === A.key) { lo = mid; } else { hi = mid; }
            }
            slope = -((lo + hi) / 2) / (deep - INSET);
            if (Math.abs(slope) < 0.005) { slope = 0; }
            slope = Math.max(-1, Math.min(1, slope));
        }
        s = (s + slope * INSET + con.len) % con.len;
        e = at(con, s);
        return { s: s, v: [e.n[0] + e.t[0] * slope, e.n[1] + e.t[1] * slope], to: B };
    }
    // Bleed outline for one run, d wide, as chains. Never reaches further than a square
    // corner does: sharp points are rounded, tight notches are filled and then united.
    function runChains(con, run, d) {
        var pts = con.flat.pts, n = pts.length, outer = [], inner = [], messy = false, i;
        function push(p, v) {
            outer.push([p[0] + v[0] * d, p[1] + v[1] * d]);
            inner.push([p[0] - v[0] * UNDER, p[1] - v[1] * UNDER]);
        }
        function arc(p, u, v) {   // rounds from direction u to direction v (counterclockwise), ends excluded
            var a = Math.atan2(u[0] * v[1] - u[1] * v[0], u[0] * v[0] + u[1] * v[1]), k = Math.ceil(Math.abs(a) / 0.1);
            for (var z = 1; z < k; z++) {
                var c = Math.cos(a * z / k), w = Math.sin(a * z / k);
                outer.push([p[0] + (u[0] * c - u[1] * w) * d, p[1] + (u[0] * w + u[1] * c) * d]);
            }
        }
        function vertex(k) {
            var h = (k + n - 1) % n, p = pts[k], a = con.t[h], b = con.t[k];
            var na = [a[1], -a[0]], nb = [b[1], -b[0]];
            var cr = a[0] * b[1] - a[1] * b[0], dt = a[0] * b[0] + a[1] * b[1];
            if (cr >= 0) {                       // corner points out
                if (!con.sharp[k]) { push(p, con.m[k]); return; }
                outer.push([p[0] + na[0] * d, p[1] + na[1] * d]);
                arc(p, na, nb);
                outer.push([p[0] + nb[0] * d, p[1] + nb[1] * d]);
                inner.push(p);
                return;
            }
            // Corner points in: the two offset edges only meet cleanly if both are long enough
            var need = d * Math.abs(cr) / Math.max(1e-9, 1 + dt);
            if (!con.sharp[k] && need * 2 <= Math.min(con.s[h + 1] - con.s[h], con.s[k + 1] - con.s[k])) { push(p, con.m[k]); return; }
            messy = true;
            outer.push([p[0] + na[0] * d, p[1] + na[1] * d]);
            outer.push(p);
            outer.push([p[0] + nb[0] * d, p[1] + nb[1] * d]);
            inner.push(p);
        }
        var chains;
        if (run.whole) {
            for (i = 0; i < n; i++) { vertex(i); }
            inner.reverse();
            chains = [polyChain(outer), polyChain(inner)];
        } else {
            push(at(con, run.s0).p, run.v0);
            for (var lap = 0; lap < 2; lap++) {
                for (i = 0; i < n; i++) {
                    var s = con.s[i] + lap * con.len;
                    if (s > run.s0 + 1e-6 && s < run.s1 - 1e-6) { vertex(i); }
                }
            }
            push(at(con, run.s1).p, run.v1);
            inner.reverse();
            chains = [polyChain(outer.concat(inner))];
        }
        if (messy) {
            try {
                var u = pathfinder("Live Pathfinder Add", [{ chains: chains, polys: [], eo: false, raw: true }]);
                if (u) { return u.chains; }
            } catch (eU) {}
        }
        return chains;
    }

    // ------------------------------------------------------------------
    // Drawing bleed
    // ------------------------------------------------------------------
    function bleedPath(parent, chains, c) {
        if (c.tex) { texturePath(parent, chains, c.tex); return; }
        drawShape(parent, chains, fillStyle(c.color));
    }
    // Copy of the image/gradient behind the art, clipped to the bleed. Uses the part
    // hidden by a mask when there is enough of it, otherwise enlarges the copy to reach.
    function texturePath(parent, chains, tex) {
        var i, w = null;
        for (i = 0; i < chains.length; i++) { var f = flatten(chains[i]).bb; w = w ? boxJoin(w, f) : f; }
        var g = parent.groupItems.add();
        var dup = tex.duplicate(g, ElementPlacement.PLACEATEND);
        var b = dup.geometricBounds, box = [b[0], b[3], b[2], b[1]];
        if (!boxIn(w, box, TOL)) {
            var t = boxJoin(w, box);
            var k = Math.max((t[2] - t[0]) / (box[2] - box[0]), (t[3] - t[1]) / (box[3] - box[1])) * 100;
            dup.resize(k, k, true, true, true, true, k, Transformation.CENTER);
            b = dup.geometricBounds;
            dup.translate((t[0] + t[2] - b[0] - b[2]) / 2, (t[1] + t[3] - b[1] - b[3]) / 2);
        }
        var m = drawShape(g, chains, fillStyle(black));
        m.move(g, ElementPlacement.PLACEATBEGINNING);
        if (m.typename === "CompoundPathItem") { m.pathItems[0].clipping = true; } else { m.clipping = true; }
        g.clipped = true;
        stats.textured++;
    }
    function chainsOf(piece) {
        var out = [];
        for (var i = 0; i < piece.contours.length; i++) { out.push(piece.contours[i].chain); }
        return out;
    }
    function drawBleeds(parent, pieces, distOf) {
        var flat = {}, order = [], i, j, k, d;
        for (i = 0; i < pieces.length; i++) {
            var pc = pieces[i];
            d = distOf(pc);
            if (!(d > 0)) { continue; }
            var spiky = false;
            for (j = 0; j < pc.contours.length; j++) { if (pc.contours[j].spiky) { spiky = true; } }
            if (pc.single && offsetWorks && !(spiky && roundJoin < 0)) {
                // Same color, same width: one offset path, so touching bleeds merge
                k = pc.single.key + "@" + d.toFixed(3) + (spiky ? "r" : "m");
                if (!flat[k]) { flat[k] = { c: pc.single, d: d, join: spiky ? roundJoin : 2, chains: [] }; order.push(flat[k]); }
                flat[k].chains = flat[k].chains.concat(chainsOf(pc));
                continue;
            }
            for (j = 0; j < pc.contours.length; j++) {
                var con = pc.contours[j], dc = d;
                if (con.hole) {   // don't let a bleed run across a small hole
                    var hb = con.flat.bb;
                    dc = Math.min(d, Math.min(hb[2] - hb[0], hb[3] - hb[1]) * 0.49);
                }
                for (k = 0; k < con.runs.length; k++) {
                    if (con.runs[k].c) { bleedPath(parent, runChains(con, con.runs[k], dc), con.runs[k].c); }
                }
            }
        }
        for (i = 0; i < order.length; i++) {
            var out = nativeOffset(order[i].chains, order[i].d, order[i].join);
            if (!out.length) { throw new Error("Offset Path returned nothing."); }
            bleedPath(parent, out, order[i].c);
        }
    }
    function gapBetween(a, b, limit) {
        var best = limit;
        for (var i = 0; i < a.contours.length; i++) {
            for (var j = 0; j < b.contours.length; j++) {
                var f = a.contours[i].flat, g = b.contours[j].flat, k, d;
                if (!boxHit(f.bb, g.bb, best)) { continue; }
                for (k = 0; k < f.pts.length; k++) { d = edgeDist(f.pts[k], [g], 0); if (d < best) { best = d; } }
                for (k = 0; k < g.pts.length; k++) { d = edgeDist(g.pts[k], [f], 0); if (d < best) { best = d; } }
            }
        }
        return best;
    }

    // ------------------------------------------------------------------
    // CutContour spot
    // ------------------------------------------------------------------
    function cutColor() {
        var i, spot = null;
        for (i = 0; i < doc.spots.length; i++) { if (doc.spots[i].name === PNC_CUT_NAME) { spot = doc.spots[i]; break; } }
        if (!spot) {
            for (i = 0; i < doc.swatches.length; i++) {   // a plain swatch is holding the name
                if (doc.swatches[i].name === PNC_CUT_NAME) { doc.swatches[i].name = PNC_CUT_NAME + " (not spot)"; break; }
            }
            spot = doc.spots.add();
            spot.name = PNC_CUT_NAME;
            var c;
            if (doc.documentColorSpace === DocumentColorSpace.RGB) {
                c = new RGBColor(); c.red = 237; c.green = 28; c.blue = 36;
            } else {
                c = new CMYKColor(); c.cyan = 0; c.magenta = 100; c.yellow = 100; c.black = 0;
            }
            spot.color = c;
        }
        if (spot.colorType !== ColorModel.SPOT) { spot.colorType = ColorModel.SPOT; }
        var sc = new SpotColor();
        sc.spot = spot;
        sc.tint = 100;
        return sc;
    }

    // ------------------------------------------------------------------
    // Run
    // ------------------------------------------------------------------
    var i, j, k, tops = [];
    for (i = 0; i < sel.length; i++) {
        var it = sel[i];
        while (it.parent && it.parent.typename === "CompoundPathItem") { it = it.parent; }
        var seen = false;
        for (j = 0; j < tops.length; j++) { if (tops[j] === it) { seen = true; break; } }
        if (!seen) { tops.push(it); }
    }
    doc.selection = null;

    var homeLayer = doc.activeLayer;
    var made = [];
    try {
        tempLayer = doc.layers.add();
        tempLayer.name = "PnC temp";
        calibrateOffset();

        // Read every selected object (selection order is top to bottom)
        var objs = [], loose = [];
        for (i = 0; i < tops.length; i++) {
            removeOldPnC(tops[i]);
            var o = { item: outlineText(tops[i]), idx: i, leaves: [], shapes: [], bb: null };
            readArt(o.item, [], o.leaves);
            for (j = 0; j < o.leaves.length; j++) {
                var vs = visibleShape(o.leaves[j]);
                if (!vs) { continue; }
                o.shapes.push(vs);
                o.bb = o.bb ? boxJoin(o.bb, vs.bb) : vs.bb;
            }
            if (o.shapes.length) { objs.push(o); } else if (o.leaves.length) { loose.push(o); }
        }
        if (!objs.length) {
            tempLayer.remove();
            tempLayer = null;
            alert("Nothing to convert. The selection has no filled shapes or images.");
            oslSignal("cancelled");
            return;
        }

        // Objects whose bleeds could reach each other become one sign, so no
        // bleed can ever print over a neighbor's art.
        var signs = cluster(objs, function (a, b) { return boxHit(a.bb, b.bb, BLEED * 2); });
        for (i = 0; i < loose.length; i++) {   // stroke-only lines ride along with the art they sit on
            var lb = null;
            for (j = 0; j < loose[i].leaves.length; j++) {
                for (k = 0; k < loose[i].leaves[j].lines.length; k++) {
                    var q = loose[i].leaves[j].lines[k].bb;
                    lb = lb ? boxJoin(lb, q) : q;
                }
            }
            for (j = 0; j < signs.length; j++) {
                var hit = false;
                for (k = 0; k < signs[j].length; k++) { if (signs[j][k].bb && boxHit(signs[j][k].bb, lb, 0)) { hit = true; break; } }
                if (hit) { signs[j].push(loose[i]); break; }
            }
        }

        var cut = cutColor();
        for (i = 0; i < signs.length; i++) { convertSign(signs[i], cut); }
    } finally {
        try { if (tempLayer) { tempLayer.remove(); } } catch (eT) {}
        try { doc.activeLayer = homeLayer; } catch (eL) {}
    }

    doc.selection = null;
    for (i = 0; i < made.length; i++) { try { made[i].selected = true; } catch (eS) {} }
    app.redraw();
    report();
    oslSignal("done");

    function convertSign(sign, cut) {
        var a, b, c, leaves = [], shapes = [];
        sign.sort(function (x, y) { return x.idx - y.idx; });
        for (a = 0; a < sign.length; a++) { leaves = leaves.concat(sign[a].leaves); shapes = shapes.concat(sign[a].shapes); }
        var pieces = silhouette(shapes);

        for (a = 0; a < pieces.length; a++) {
            var pc = pieces[a], same = true, first = null;
            for (b = 0; b < pc.contours.length; b++) {
                var con = pc.contours[b];
                measure(con);
                con.runs = edgeRuns(con, leaves);
                for (c = 0; c < con.runs.length; c++) {
                    var rc = con.runs[c].c;
                    if (!rc) { continue; }
                    if (!first) { first = rc; } else if (first.key !== rc.key) { same = false; }
                }
            }
            pc.single = same ? first : null;
            pc.near = Infinity;
        }
        // Different colors closer than two bleeds: also protect each with half the gap
        for (a = 0; a < pieces.length; a++) {
            for (b = a + 1; b < pieces.length; b++) {
                var P = pieces[a], Q = pieces[b];
                if (!boxHit(P.bb, Q.bb, BLEED * 2)) { continue; }
                if (P.single && Q.single && P.single.key === Q.single.key) { continue; }
                var g = gapBetween(P, Q, BLEED * 2);
                if (g >= BLEED * 2) { continue; }
                if (g < 0.02 * IN) { stats.touching++; } else { stats.tight++; }
                P.near = Math.min(P.near, g);
                Q.near = Math.min(Q.near, g);
            }
        }
        for (a = 0; a < leaves.length; a++) {   // hairline outlines sitting on the cut line
            var L = leaves[a];
            if (!L.stroke || L.half >= HAIR || L.open) { continue; }
            for (b = 0; b < pieces.length; b++) {
                var of = pieces[b].contours[0].flat;
                if (boxIn(L.lines[0].bb, of.bb, TOL) && boxIn(of.bb, L.lines[0].bb, TOL)) { stats.thinOutline++; break; }
            }
        }

        // Keep the art's order: cut on top, art, bleed at the bottom
        var wrap;
        if (sign.length === 1 && sign[0].item.typename === "GroupItem" && sign[0].item.name === PNC_NAME_SIGN) {
            wrap = sign[0].item;
        } else {
            wrap = sign[0].item.parent.groupItems.add();
            wrap.name = PNC_NAME_SIGN;
            wrap.move(sign[0].item, ElementPlacement.PLACEBEFORE);
            for (a = 0; a < sign.length; a++) { sign[a].item.move(wrap, ElementPlacement.PLACEATEND); }
        }
        var bg = wrap.groupItems.add();
        bg.name = PNC_NAME_BLEED;
        bg.move(wrap, ElementPlacement.PLACEATEND);
        drawBleeds(bg, pieces, function () { return BLEED; });
        drawBleeds(bg, pieces, function (p) {
            return p.near < BLEED * 2 && p.near >= 0.02 * IN ? p.near * 0.5 : 0;
        });

        var cg = wrap.groupItems.add();
        cg.name = PNC_NAME_CUT;
        cg.move(wrap, ElementPlacement.PLACEATBEGINNING);
        for (a = 0; a < pieces.length; a++) {
            drawShape(cg, chainsOf(pieces[a]), function (p) {
                p.filled = false;
                p.stroked = true;
                p.strokeColor = cut;
                p.strokeWidth = PNC_STROKE_PT / sf;
                p.strokeDashes = [];
            });
            stats.pieces++;
        }
        made.push(wrap);
    }

    // Quiet when everything is clean
    function report() {
        var m = [];
        if (stats.textured) { m.push(stats.textured + " image/gradient bleed(s) were extended behind the art. Check how they line up at the cut."); }
        if (stats.touching) { m.push(stats.touching + " spot(s) where different colors nearly touch but don't overlap. Check for a hairline gap being cut."); }
        if (stats.tight) { m.push(stats.tight + " spot(s) where different colors are closer than two bleeds. The bleed is split between them."); }
        if (stats.thinOutline) { m.push(stats.thinOutline + " thin outline(s) sit right on the cut line. Delete them if they aren't part of the art."); }
        if (stats.oldCuts) { m.push(stats.oldCuts + " cut path(s) were already in the selection and were left alone. Check for doubled cuts."); }
        if (stats.textFailed) { m.push(stats.textFailed + " text object(s) could not be outlined (locked, hidden or empty)."); }
        if (stats.skipped) { m.push(stats.skipped + " compound path(s) could not be read. Release and remake them, then run again."); }
        if (!offsetWorks) { m.push("Offset Path did not respond, so bleeds were drawn as plain rings."); }
        if (m.length) { alert("PnC Converter: " + stats.pieces + " cut piece(s) made.\n\n- " + m.join("\n- ")); }
    }
}
