// The shape bar on .doc shapes: they are read as the same markup as .docx shapes, so the .docx
// hooks draw them. The gallery offers the presets a .doc can store (an MSOSPT of the same outline).
// A gallery line stores its preset and its arrowheads, as a read line does.
import type { ShapeHooks, ShapeWrap } from "../../core/types";
import { docxShapeHooks, galleryPreset, retypeFrom } from "../docx/shape-hooks";
import { PRESET_SPT } from "./shape-records";
import { ADJ_RULES } from "./shape-adjust";

// Handles only where the type's adjust values can be stored (a rule maps them).
const adjustable = (shape: HTMLElement): boolean => {
  const spt = PRESET_SPT[shape.getAttribute("data-shape-prst") ?? ""];
  return spt !== undefined && !!ADJ_RULES[spt];
};

const ALL: ShapeWrap[] = ["inline", "square", "tight", "topbottom", "behind", "front"];

function create(id: string): HTMLElement | undefined {
  const el = docxShapeHooks.create!(id);
  if (!el) return el;
  el.setAttribute("data-doc-upright", ""); // a .doc keeps the text upright when the shape turns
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
  handles: (shape) => (adjustable(shape) ? docxShapeHooks.handles!(shape) : undefined),
  moveHandle(shape, i, x, y) {
    if (adjustable(shape)) docxShapeHooks.moveHandle!(shape, i, x, y);
  },
  textBox: true,
  options: true,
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
    if (fresh) retypeFrom(shape, fresh);
  },
};
