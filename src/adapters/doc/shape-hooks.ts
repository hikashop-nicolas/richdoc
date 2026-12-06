// The shape bar on .doc shapes: they are read as the same markup as .docx shapes, so the .docx
// hooks draw them. The gallery offers the presets a .doc can store (an MSOSPT of the same outline).
import type { ShapeHooks, ShapeWrap } from "../../core/types";
import { docxShapeHooks, galleryPreset } from "../docx/shape-hooks";
import { PRESET_SPT } from "./shape-records";

const ALL: ShapeWrap[] = ["inline", "square", "tight", "topbottom", "behind", "front"];

export const docShapeHooks: ShapeHooks = {
  redraw: docxShapeHooks.redraw,
  textBox: true,
  create: docxShapeHooks.create,
  gallery() {
    return (docxShapeHooks.gallery?.() ?? [])
      .map((g) => ({ ...g, items: g.items.filter((it) => galleryPreset(it.id).prst in PRESET_SPT) }))
      .filter((g) => g.items.length);
  },
  // In line with the text only as read (a SHAPE field); a .doc stores no other inline shape.
  wraps: (shape) => (shape.getAttribute("data-doc-inline") === "1" ? ALL : ALL.slice(1)),
  presets: true,
};
