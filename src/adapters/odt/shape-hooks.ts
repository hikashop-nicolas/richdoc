// The shape bar on odt drawings: their look and size are read from the shape element, edits are
// kept as data-shape-edit and the drawing is redrawn from its original element with them. New
// drawings come from the same gallery as docx, written as LibreOffice writes Word's presets.
import type { ShapeHooks, ShapeLook, ShapeWrap } from "../../core/types";
import { newShapeEl } from "../../core/feature/shape-edit";
import { docxShapeHooks, galleryPreset } from "../docx/shape-hooks";
import { adjustToward, adjustValues, presetGeometry, presetHandles } from "../docx/drawingml-geom";
import { PRESETS } from "../docx/preset-shapes";
import { odfHandles } from "./geometry";
import { ooxmlGeometryXml } from "./ooxml-shape";
import { odtShapeContext } from "./read";
import { isShapeTag, shapeHtml, transformOf, type Look, type ShapeCtx } from "./shapes";
import { ARROW_MARKER, applyGeometry, boxCorner, editOf, rotationOf, setEditOf, turnable, type OdtShapeEdit } from "./shape-edit";

const EDIT_STYLE = "__rdoc_edit";
const NS = 'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"';
const WRAP_VALUE = { square: "parallel", tight: "dynamic", topbottom: "none", behind: "run-through", front: "run-through" } as const;

/** A look with an edit's fill, outline, line ends and wrap. */
function edited(base: Look, e: OdtShapeEdit, paint: boolean): Look {
  const look = { ...base };
  if (paint) {
    if ("fill" in e) { look.fill = !!e.fill; if (e.fill) look.fillColor = e.fill; }
    if ("line" in e || "lineW" in e) {
      if (!e.line || !e.lineW) look.stroke = "none";
      else { if (look.stroke === "none") look.stroke = "solid"; look.strokeColor = e.line; look.strokeWidth = e.lineW; }
    }
    if (e.dash && look.stroke !== "none") { look.stroke = e.dash === "solid" ? "solid" : "dash"; look.dotted = e.dash === "dotted"; }
    if (e.alpha !== undefined) look.opacity = e.alpha;
    if (e.ends) {
      look.markerEnd = ARROW_MARKER.name;
      look.markerEndWidth = 11.3; // 0.3 cm
      if (e.ends === "both") { look.markerStart = ARROW_MARKER.name; look.markerStartWidth = 11.3; }
    }
  }
  if (e.wrap && e.wrap !== "inline") {
    const through = e.wrap === "behind" || e.wrap === "front";
    look.wrap = WRAP_VALUE[e.wrap];
    look.runThrough = through ? (e.wrap === "behind" ? "background" : "foreground") : undefined;
    // As the writer does: running through, it keeps offsets it already had; else it is offset
    // from its paragraph. Wrapped, it is aligned across its paragraph, at its top.
    if (!through || !/^from-/.test(look.hpos ?? "")) { look.hpos = through ? "from-left" : e.align ?? "left"; look.hrel = "paragraph"; }
    if (!through || !/^from-/.test(look.vpos ?? "")) { look.vpos = through ? "from-top" : "top"; look.vrel = "paragraph"; }
  }
  return look;
}

const cm = (px: number) => `${Math.round((px * 2.54 / 96) * 1000) / 1000}cm`;

/** A gallery shape as odt XML, in line with the text: a custom shape drawn from the preset's
 *  formulas, or a plain path for the lines (which take arrowheads). */
function galleryXml(id: string, w: number, h: number): { xml: string; line: boolean } | undefined {
  const e = galleryPreset(id);
  const paths = presetGeometry(e.prst, w, h);
  if (!paths) return undefined;
  const line = paths.every((p) => !p.closed && p.fill === "none") || !!e.ends || /^(line|straightConnector1|bentConnector3|curvedConnector3)$/.test(e.prst);
  const size = `svg:width="${cm(w)}" svg:height="${cm(h)}"`;
  if (line) {
    const d = paths.map((p) => p.d).join(" ");
    return { xml: `<draw:path ${NS} text:anchor-type="as-char" svg:y="0cm" ${size} svg:viewBox="0 0 ${Math.round(w)} ${Math.round(h)}" svg:d="${d}"/>`, line };
  }
  // A Word preset as LibreOffice keeps one: its formulas, adjust values and handles.
  const geom = ooxmlGeometryXml(e.prst);
  if (!geom) return undefined;
  return { xml: `<draw:custom-shape ${NS} xmlns:drawooo="http://openoffice.org/2010/draw" text:anchor-type="as-char" svg:y="0cm" ${size}>${geom}</draw:custom-shape>`, line };
}

export function odtShapeHooks(getFiles: () => Record<string, Uint8Array>): ShapeHooks {
  let ctx: ShapeCtx | undefined;
  const sctx = () => {
    if (!ctx) {
      ctx = odtShapeContext(getFiles());
      if (!ctx.markers.has(ARROW_MARKER.name)) ctx.markers.set(ARROW_MARKER.name, { vb: ARROW_MARKER.vb.split(" ").map(Number) as [number, number, number, number], d: ARROW_MARKER.d });
    }
    return ctx;
  };
  const lastPos = new WeakMap<HTMLElement, { left: number; top: number }>();
  const boxOf = (s: HTMLElement) => s.querySelector<HTMLElement>(":scope > .odt-shape-box");
  const pos = (b: HTMLElement) => ({ left: parseFloat(b.style.left) || 0, top: parseFloat(b.style.top) || 0 });
  const rootTag = (s: HTMLElement) => /^<([\w:-]+)/.exec(s.getAttribute("data-odt-xml") ?? "")?.[1] ?? "";

  const redraw = (s: HTMLElement): void => {
    const xml = s.getAttribute("data-odt-xml");
    if (!xml) return;
    const el = new DOMParser().parseFromString(xml, "application/xml").documentElement;
    if (!el || el.getElementsByTagName("parsererror").length) return;
    const e = editOf(s);
    applyGeometry(el, e);
    const c = sctx();
    const base = (n: string) => c.looks.get(n) ?? c.looks.get("")!;
    const temp: string[] = [];
    const restyle = (n: Element, paint: boolean) => {
      const key = `${EDIT_STYLE}${temp.length}`;
      c.looks.set(key, edited(base(n.getAttribute("draw:style-name") ?? ""), e, paint));
      n.setAttribute("draw:style-name", key);
      temp.push(key);
    };
    if (el.tagName === "draw:g") {
      // The group wraps as a whole; its members take the look.
      if (e.wrap) restyle(el, false);
      if ("fill" in e || "line" in e) for (const m of Array.from(el.getElementsByTagName("*"))) if (m.tagName !== "draw:g" && isShapeTag(m.tagName)) restyle(m, true);
    } else restyle(el, true);
    const html = shapeHtml(el, c, s.tagName === "DIV" ? "block" : "inline");
    for (const k of temp) c.looks.delete(k);
    if (!html) return;
    const tmp = document.createElement("div");
    tmp.innerHTML = html;
    const fresh = tmp.firstElementChild as HTMLElement | null;
    if (!fresh) return;
    s.replaceChildren(...Array.from(fresh.childNodes));
    // Its wrap, alignment and model attributes follow the redrawn drawing.
    for (const a of Array.from(s.attributes)) if (/^data-shape-(?!edit|dirty)/.test(a.name) && !fresh.hasAttribute(a.name)) s.removeAttribute(a.name);
    for (const a of Array.from(fresh.attributes)) if (/^data-shape-/.test(a.name)) s.setAttribute(a.name, a.value);
    const st = fresh.getAttribute("style");
    if (st) s.setAttribute("style", st); else s.removeAttribute("style");
  };

  const attr = (s: HTMLElement, n: string) => s.getAttribute(`data-shape-${n}`) ?? "";
  const rootOf = (s: HTMLElement): Element | null => {
    const el = new DOMParser().parseFromString(s.getAttribute("data-odt-xml") ?? "", "application/xml").documentElement;
    return el && !el.getElementsByTagName("parsererror").length && el.tagName !== "parsererror" ? el : null;
  };
  const color = (v: string): string | null => (!v || v === "none" ? null : v);
  const update = (s: HTMLElement, f: (e: OdtShapeEdit) => void) => {
    const e: OdtShapeEdit = { ...editOf(s) };
    f(e);
    setEditOf(s, e);
    redraw(s);
  };

  /** The custom shapes of a drawing as drawn now (edits applied): the drawing itself, or each in
   *  a group, with how a point of its own (px, y down) lands in its picture, and back. */
  const customShapes = (s: HTMLElement) => {
    const xml = s.getAttribute("data-odt-xml");
    const svg = s.querySelector<SVGSVGElement>("svg.odt-shape-svg");
    if (!xml || !svg) return [];
    const root = new DOMParser().parseFromString(xml, "application/xml").documentElement;
    if (!root) return [];
    const e = editOf(s);
    applyGeometry(root, e);
    const c = sctx();
    const vb = (svg.getAttribute("viewBox") ?? "0 0 0 0").split(/[\s,]+/).map(Number);
    const els = root.tagName === "draw:custom-shape" ? [root] : Array.from(root.getElementsByTagName("draw:custom-shape"));
    return els.flatMap((el, member) => {
      const g = Array.from(el.children).find((k) => k.tagName === "draw:enhanced-geometry");
      if (!g) return [];
      const L = (n: string) => c.lenToPx(el.getAttribute(n)) ?? 0;
      const w = L("svg:width"), h = L("svg:height");
      if (!(w > 0) || !(h > 0)) return [];
      // Its own point to its place: turned and moved by draw:transform, or set at svg:x / svg:y.
      const xf = transformOf(el, c) ?? ((p: [number, number]): [number, number] => [p[0] + L("svg:x"), p[1] + L("svg:y")]);
      const o = xf([0, 0]), ex = xf([1, 0]), ey = xf([0, 1]);
      const m = [ex[0] - o[0], ex[1] - o[1], ey[0] - o[0], ey[1] - o[1]];
      const det = m[0]! * m[3]! - m[1]! * m[2]! || 1;
      const type = g.getAttribute("draw:type") ?? "";
      return [{
        g, w, h, member: root === el ? -1 : member,
        prst: type.startsWith("ooxml-") && PRESETS[type.slice(6)] ? type.slice(6) : undefined,
        mh: g.getAttribute("draw:mirror-horizontal") === "true", mv: g.getAttribute("draw:mirror-vertical") === "true",
        mods: (g.getAttribute("draw:modifiers") ?? "").trim().split(/[\s,]+/).filter(Boolean).map(Number),
        toFrame: (x: number, y: number) => { const q = xf([x, y]); return { x: q[0] - (vb[0] ?? 0), y: q[1] - (vb[1] ?? 0) }; },
        fromFrame: (x: number, y: number) => {
          const dx = x + (vb[0] ?? 0) - o[0], dy = y + (vb[1] ?? 0) - o[1];
          return { x: (dx * m[3]! - dy * m[2]!) / det, y: (dy * m[0]! - dx * m[1]!) / det };
        },
      }];
    });
  };
  type Custom = ReturnType<typeof customShapes>[number];
  /** A Word preset's adjust values from its modifiers (in the order of its adjust list). */
  const adjOf = (prst: string, mods: number[]) => Object.fromEntries(PRESETS[prst]![0].map(([n], k) => [n, `val ${mods[k] ?? adjustValues(prst)[n]}`]));
  /** A custom shape's handles, in its own px (mirrors applied). */
  const ownHandles = (k: Custom): { x: number; y: number }[] => {
    let pts: { x: number; y: number }[];
    if (k.prst) pts = presetHandles(k.prst, k.w, k.h, adjOf(k.prst, k.mods)).map(({ x, y }) => ({ x, y }));
    else {
      const { vb, handles } = odfHandles(k.g, k.w, k.h);
      pts = handles.filter((h) => h.refs.length).map((h) => ({ x: ((h.x - vb[0]) * k.w) / (vb[2] || 1), y: ((h.y - vb[1]) * k.h) / (vb[3] || 1) }));
    }
    return pts.map(({ x, y }) => ({ x: k.mh ? k.w - x : x, y: k.mv ? k.h - y : y }));
  };
  /** Every handle of a drawing, in order: its custom shape and that one's own handle number. */
  const allHandles = (s: HTMLElement) => customShapes(s).flatMap((k) => ownHandles(k).map((p, j) => ({ k, j, ...k.toFrame(p.x, p.y) })));

  return {
    redraw,
    handles(s) {
      const hs = allHandles(s);
      const frame = s.querySelector<SVGSVGElement>("svg.odt-shape-svg") as unknown as HTMLElement | null;
      return hs.length && frame ? { frame, points: hs.map(({ x, y }) => ({ x, y })) } : undefined;
    },
    moveHandle(s, i, fx, fy) {
      const hd = allHandles(s)[i];
      if (!hd) return;
      const { k, j } = hd;
      let { x: lx, y: ly } = k.fromFrame(fx, fy);
      if (k.mh) lx = k.w - lx;
      if (k.mv) ly = k.h - ly;
      let mods: number[];
      if (k.prst) {
        const adj = adjustToward(k.prst, k.w, k.h, adjOf(k.prst, k.mods), j, lx, ly);
        mods = PRESETS[k.prst]![0].map(([n]) => Number(adj[n]!.split(/\s+/)[1]) || 0);
      } else {
        const { vb, handles, modifiers } = odfHandles(k.g, k.w, k.h);
        const h = handles.filter((x) => x.refs.length)[j];
        if (!h) return;
        mods = [...modifiers];
        // The pointer in the geometry's view box; each modifier the handle moves follows it.
        const vx = vb[0] + (lx * vb[2]) / k.w, vy = vb[1] + (ly * vb[3]) / k.h;
        for (const r of h.refs) {
          const c = h.polar ?? [0, 0];
          const v = r.axis === "x" ? vx : r.axis === "y" ? vy : r.axis === "r" ? Math.hypot(vx - c[0], vy - c[1]) : (Math.atan2(-(vy - c[1]), vx - c[0]) * 180) / Math.PI;
          while (mods.length <= r.index) mods.push(0);
          mods[r.index] = Math.min(Math.max(v, Math.min(r.min, r.max)), Math.max(r.min, r.max));
        }
      }
      update(s, (e) => {
        if (k.member < 0) e.mods = mods;
        else e.memberMods = { ...(e.memberMods ?? {}), [k.member]: mods };
      });
    },
    gallery: () => docxShapeHooks.gallery!(),
    textBox: true,
    // Text boxes (frames) take the options but rotation, which Writer frames do not have.
    options: true,
    optionsFor: () => ["dash", "alpha", "text", "pos"],
    // A text box on the page only floats; one holding tables cannot go in line with the text.
    wraps(s): ShapeWrap[] {
      if (s.hasAttribute("data-shape-page")) return ["behind", "front"];
      if (s.tagName === "DIV") return ["square", "tight", "topbottom", "behind", "front"];
      return ["inline", "square", "tight", "topbottom", "behind", "front"];
    },
    // A custom shape changes type by its geometry; its look, size and text stay.
    retypable: (s) => rootTag(s) === "draw:custom-shape",
    retype(s, id) {
      if (rootTag(s) !== "draw:custom-shape") return;
      const p = galleryPreset(id);
      if (!PRESETS[p.prst]) return;
      update(s, (e) => {
        e.prst = p.prst;
        delete e.mods;
        if (p.ends) { e.ends = p.ends; e.fill = null; } else delete e.ends;
      });
    },
    create(id) {
      // A text box is a CSS box with editable text, written as a draw:frame with a draw:text-box.
      if (id === "textbox") return newShapeEl("textbox");
      const lineish = !!galleryPreset(id).ends || /^(line|arrowLine|doubleArrowLine|elbowArrow|curvedArrow)$/.test(id);
      const w = 144, h = lineish ? 72 : 96;
      const g = galleryXml(id, w, h);
      if (!g) return undefined;
      const s = document.createElement("span");
      s.className = "odt-shape";
      s.contentEditable = "false";
      s.setAttribute("data-odt-xml", g.xml);
      s.setAttribute("data-shape-wrap", "inline");
      const ends = galleryPreset(id).ends;
      setEditOf(s, g.line ? { fill: null, line: "#4472c4", lineW: 2, ...(ends ? { ends } : {}) } : { fill: "#4472c4", line: "#2f528f", lineW: 1 });
      redraw(s);
      return s;
    },
    model: {
      selector: ".odt-shape",
      get(s): (ShapeLook & { group?: boolean; groupLook?: boolean; fixedSize?: boolean }) | undefined {
        const e = editOf(s);
        const group = s.hasAttribute("data-shape-group");
        const b = boxOf(s) ?? s;
        return {
          fill: "fill" in e ? e.fill ?? null : color(attr(s, "fill")),
          line: "line" in e ? e.line ?? null : color(attr(s, "line")),
          lineW: "lineW" in e ? e.lineW ?? 0 : Number(attr(s, "linew")) || 0,
          w: e.w ?? (Number(attr(s, "w")) || b.offsetWidth),
          h: e.h ?? (Number(attr(s, "h")) || b.offsetHeight),
          ...(group ? { group: true, groupLook: true } : {}),
        };
      },
      set(s, patch) {
        update(s, (e) => {
          if ("fill" in patch) e.fill = patch.fill ?? null;
          if ("line" in patch || "lineW" in patch) { e.line = patch.line ?? null; e.lineW = patch.lineW ?? 0; }
          if (patch.w) e.w = patch.w; // a group stretches its members to it
          if (patch.h) e.h = patch.h;
        });
      },
      posEl(s) {
        const b = /^(behind|front)$/.test(s.getAttribute("data-shape-wrap") ?? "") ? boxOf(s) : null;
        if (b) lastPos.set(s, pos(b)); // the move is measured from here when the drag ends
        return b;
      },
      moved(s) {
        const b = boxOf(s), from = lastPos.get(s);
        if (!b || !from) return;
        const now = pos(b);
        const e = editOf(s);
        e.dx = (e.dx ?? 0) + now.left - from.left;
        e.dy = (e.dy ?? 0) + now.top - from.top;
        setEditOf(s, e);
        for (const [a, d] of [["bx", now.left - from.left], ["by", now.top - from.top]] as const) {
          const v = parseFloat(s.getAttribute(`data-shape-${a}`) ?? "");
          if (Number.isFinite(v)) s.setAttribute(`data-shape-${a}`, String(Math.round((v + d) * 100) / 100));
        }
        lastPos.set(s, now);
      },
      setWrap(s, wrap, align) {
        update(s, (e) => {
          e.wrap = wrap;
          e.align = align;
          if (wrap === "inline") { delete e.dx; delete e.dy; }
        });
      },
      wraps(s): ShapeWrap[] {
        // On the page (between paragraphs) a drawing can only float; a connector stays with the
        // shapes it joins, so it does not go in line.
        if (s.tagName === "DIV") return ["behind", "front"];
        if (/^draw:(connector|measure)$/.test(rootTag(s))) return ["square", "tight", "topbottom", "behind", "front"];
        return ["inline", "square", "tight", "topbottom", "behind", "front"];
      },
      options: {
        get(s) {
          const e = editOf(s);
          const root = rootOf(s);
          const op = parseFloat(attr(s, "opacity"));
          // A box is placed by its unturned corner, anything else by what it covers.
          const corner = root && turnable(root) ? boxCorner(root) : null;
          const bx = corner ? corner.x + (e.dx ?? 0) : parseFloat(attr(s, "bx")), by = corner ? corner.y + (e.dy ?? 0) : parseFloat(attr(s, "by"));
          return {
            rot: e.rot ?? (root ? rotationOf(root) : 0),
            dash: e.dash ?? ((attr(s, "dash") || "solid") as "solid" | "dashed" | "dotted"),
            alpha: e.alpha ?? (Number.isFinite(op) ? op : 1),
            lined: attr(s, "line") !== "none" && !!attr(s, "line"),
            filled: attr(s, "fill") !== "none" && !!attr(s, "fill"),
            ...(Number.isFinite(bx) ? { x: bx, y: Number.isFinite(by) ? by : 0 } : {}),
          };
        },
        set(s, p) {
          update(s, (e) => {
            if (p.rot !== undefined) e.rot = p.rot;
            if (p.dash) e.dash = p.dash;
            if (p.alpha !== undefined) e.alpha = Math.max(0, Math.min(1, p.alpha));
            // Typed position: moved by what separates it from where it is now.
            const root = rootOf(s), corner = root && turnable(root) ? boxCorner(root) : null;
            const bx = corner ? corner.x + (e.dx ?? 0) : parseFloat(attr(s, "bx")), by = corner ? corner.y + (e.dy ?? 0) : parseFloat(attr(s, "by"));
            if (p.x !== undefined && Number.isFinite(bx)) e.dx = (e.dx ?? 0) + p.x - bx;
            if (p.y !== undefined && Number.isFinite(by)) e.dy = (e.dy ?? 0) + p.y - by;
          });
        },
        which(s) {
          const root = rootOf(s);
          if (!root) return [];
          // A group turns, dashes and fades member by member: only placed here.
          if (root.tagName === "draw:g") return ["pos"];
          const box = turnable(root);
          return [...(box ? ["rot" as const] : []), "dash", ...(box ? ["alpha" as const] : []), "pos"];
        },
      },
    },
  };
}
