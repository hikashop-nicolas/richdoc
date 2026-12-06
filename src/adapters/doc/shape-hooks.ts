// The shape bar on .doc shapes: they are read as the same markup as .docx shapes, so the .docx
// hooks draw them. The gallery offers the presets a .doc can store (an MSOSPT of the same outline).
// A gallery line stores its preset and its arrowheads, as a read line does.
import type { ShapeHooks, ShapeWrap } from "../../core/types";
import { docxShapeHooks, galleryPreset } from "../docx/shape-hooks";
import { PRESET_SPT } from "./shape-records";

const ALL: ShapeWrap[] = ["inline", "square", "tight", "topbottom", "behind", "front"];

function create(id: string): HTMLElement | undefined {
  const el = docxShapeHooks.create!(id);
  if (!el) return el;
  const e = galleryPreset(id);
  if (e.prst !== id && el.hasAttribute("data-shape-prst")) {
    el.setAttribute("data-shape-prst", e.prst);
    if (e.ends) el.setAttribute("data-shape-tail", "triangle med med");
    if (e.ends === "both") el.setAttribute("data-shape-head", "triangle med med");
  }
  return el;
}

export const docShapeHooks: ShapeHooks = {
  redraw: docxShapeHooks.redraw,
  textBox: true,
  create,
  gallery() {
    return (docxShapeHooks.gallery?.() ?? [])
      .map((g) => ({ ...g, items: g.items.filter((it) => galleryPreset(it.id).prst in PRESET_SPT) }))
      .filter((g) => g.items.length);
  },
  // In line with the text only as read (a SHAPE field); a .doc stores no other inline shape.
  // A frame is never in line nor behind the text (its wrap has no such value).
  wraps: (shape) => (shape.hasAttribute("data-doc-frame") ? ALL.filter((w) => w !== "inline" && w !== "behind")
    : shape.getAttribute("data-doc-inline") === "1" ? ALL : ALL.slice(1)),
  retype(shape, id) {
    const fresh = create(id);
    if (!fresh) return;
    for (const a of ["data-shape-prst", "data-shape-head", "data-shape-tail"]) {
      const v = fresh.getAttribute(a);
      if (v) shape.setAttribute(a, v); else shape.removeAttribute(a);
    }
    shape.removeAttribute("data-shape-adj");
    shape.removeAttribute("data-shape-adjs");
    const box = shape.querySelector<HTMLElement>(":scope > .docx-shape-box"), fbox = fresh.querySelector<HTMLElement>(":scope > .docx-shape-box");
    if (!box || !fbox) return;
    box.querySelector(":scope > svg.rdoc-shape-geom")?.remove();
    // A text box holds text: one made from a line gets a body.
    const fbody = fbox.querySelector(":scope > .docx-shape-body");
    if (fbody && !box.querySelector(":scope > .docx-shape-body")) box.appendChild(fbody);
    // Drawn from its outline, or a CSS box (a rectangle, a rounded one, an ellipse).
    if (fbox.hasAttribute("data-geom")) { box.setAttribute("data-geom", ""); box.style.borderRadius = ""; }
    else { box.removeAttribute("data-geom"); box.style.borderRadius = fbox.style.borderRadius; }
    docxShapeHooks.redraw?.(shape);
  },
};
