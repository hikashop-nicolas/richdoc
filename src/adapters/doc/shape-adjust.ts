// A .doc shape's adjust values ([MS-ODRAW] adjustValue .. adjust10Value) as the adjust guides of
// the DrawingML preset that draws it (ECMA-376 presetShapeDefinitions), and back. MS-ODRAW values
// sit in the shape's 21600 x 21600 frame, stretched to its box (corner shapes keep their corners
// square through a stretch point); DrawingML ones are mostly a share of the shorter side (ss).
import { PRESETS } from "../docx/preset-shapes";
import { adjustValues } from "../docx/drawingml-geom";

/** Word's trapezoid is DrawingML's upside down: it is read and written flipped. */
export const SPT_TRAPEZOID = 8;

/** The property id of adjust value `i` (adjustValue = 0x147). */
export const ADJ_PROP = 0x147;

/** One guide from one MS-ODRAW value: guide = (mul * value + add) / 21600 * 100000 * scale,
 *  where scale is 1, w / ss ("w"), h / ss ("h") or their mean ("m": a ring or fold Word draws
 *  wider across a wide box, where DrawingML keeps one width). */
type Term = [msoIndex: number, mul: number, add: number, scale: 1 | "w" | "h" | "m"];
interface Rule { def: number[]; terms: Record<string, Term> }

const arrowR: Rule = { def: [16200, 5400], terms: { adj1: [1, -2, 21600, 1], adj2: [0, -1, 21600, "w"] } };
const corner = (d: number): Rule => ({ def: [d], terms: { adj: [0, 1, 0, 1] } });
const starN: Rule = { def: [2700], terms: { adj: [0, -1, 10800, 1] } };
const wedge: Rule = { def: [1350, 25920], terms: { adj1: [0, 1, -10800, 1], adj2: [1, 1, -10800, 1] } };
const bracket: Rule = { def: [1800], terms: { adj: [0, 1, 0, "h"] } };
const brace: Rule = { def: [1800, 10800], terms: { adj1: [0, 1, 0, "h"], adj2: [1, 1, 0, 1] } };
const scroll = corner(2700);

/** MSOSPT -> how its adjust values become the preset's. */
export const ADJ_RULES: Record<number, Rule> = {
  2: corner(3600), // roundRect
  5: { def: [10800], terms: { adj: [0, 1, 0, 1] } }, // triangle
  7: { def: [5400], terms: { adj: [0, 1, 0, "w"] } }, // parallelogram
  8: { def: [5400], terms: { adj: [0, 1, 0, "w"] } }, // trapezoid
  9: { def: [5400], terms: { adj: [0, 1, 0, "w"] } }, // hexagon
  10: corner(6326), // octagon
  11: corner(5400), // plus
  13: arrowR, 14: arrowR,
  15: { def: [16200], terms: { adj: [0, -1, 21600, "w"] } }, // homePlate
  16: corner(5400), // cube
  21: corner(3600), // plaque
  22: { def: [5400], terms: { adj: [0, 1, 0, "h"] } }, // can
  23: { def: [5400], terms: { adj: [0, 1, 0, "m"] } }, // donut
  55: { def: [16200], terms: { adj: [0, -1, 21600, "w"] } }, // chevron
  57: { def: [2700], terms: { adj: [0, 1, 0, "m"] } }, // noSmoking
  58: { def: [2538], terms: { adj: [0, -1, 10800, 1] } }, // star8
  59: starN, 60: starN, 92: starN,
  61: wedge, 62: wedge, 63: wedge, 106: wedge,
  64: { def: [2809, 10800], terms: { adj1: [0, 1, 0, 1], adj2: [1, 1, -10800, 1] } }, // wave
  188: { def: [1404, 10800], terms: { adj1: [0, 1, 0, 1], adj2: [1, 1, -10800, 1] } }, // doubleWave
  65: { def: [18900], terms: { adj: [0, -1, 21600, "m"] } }, // foldedCorner
  66: { def: [5400, 5400], terms: { adj1: [1, -2, 21600, 1], adj2: [0, 1, 0, "w"] } }, // leftArrow
  67: { def: [16200, 5400], terms: { adj1: [1, -2, 21600, 1], adj2: [0, -1, 21600, "h"] } }, // downArrow
  68: { def: [5400, 5400], terms: { adj1: [1, -2, 21600, 1], adj2: [0, 1, 0, "h"] } }, // upArrow
  69: { def: [4320, 5400], terms: { adj1: [1, -2, 21600, 1], adj2: [0, 1, 0, "w"] } }, // leftRightArrow
  70: { def: [5400, 4320], terms: { adj1: [0, -2, 21600, 1], adj2: [1, 1, 0, "h"] } }, // upDownArrow
  76: { def: [6480, 8640, 4320], terms: { adj1: [1, -2, 21600, 1], adj2: [0, -1, 10800, 1], adj3: [2, 1, 0, 1] } }, // quadArrow
  77: { def: [7200, 5400, 3600, 8100], terms: { adj1: [3, -2, 21600, "h"], adj2: [1, -1, 10800, "h"], adj3: [2, 1, 0, "w"], adj4: [0, -1, 21600, 1] } },
  78: { def: [14400, 5400, 18000, 8100], terms: { adj1: [3, -2, 21600, "h"], adj2: [1, -1, 10800, "h"], adj3: [2, -1, 21600, "w"], adj4: [0, 1, 0, 1] } },
  79: { def: [7200, 5400, 3600, 8100], terms: { adj1: [3, -2, 21600, "w"], adj2: [1, -1, 10800, "w"], adj3: [2, 1, 0, "h"], adj4: [0, -1, 21600, 1] } },
  80: { def: [14400, 5400, 18000, 8100], terms: { adj1: [3, -2, 21600, "w"], adj2: [1, -1, 10800, "w"], adj3: [2, -1, 21600, "h"], adj4: [0, 1, 0, 1] } },
  81: { def: [5400, 5500, 2700, 8100], terms: { adj1: [3, -2, 21600, "h"], adj2: [1, -1, 10800, "h"], adj3: [2, 1, 0, "w"], adj4: [0, -2, 21600, 1] } },
  84: corner(2700), // bevel
  85: bracket, 86: bracket,
  87: brace, 88: brace,
  93: arrowR, 94: arrowR, // striped, notched
  96: { def: [17520], terms: { adj: [0, 1, -16515, 1] } }, // smileyFace
  97: scroll, 98: scroll,
  183: corner(5400), // sun
  184: corner(10800), // moon
  185: corner(3700), // bracketPair
  186: corner(1800), // bracePair
  187: { def: [8100], terms: { adj: [0, -1, 10800, 1] } }, // star4
};

const scaleOf = (s: Term[3], w: number, h: number) => {
  const ss = Math.min(w, h) || 1;
  return s === "w" ? w / ss : s === "h" ? h / ss : s === "m" ? (w + h) / 2 / ss : 1;
};
const toGuide = (t: Term, m: number, w: number, h: number) => ((t[1] * m + t[2]) / 21600) * 100000 * scaleOf(t[3], w, h);
const toMso = (t: Term, a: number, w: number, h: number) => ((a / scaleOf(t[3], w, h)) * 21600 / 100000 - t[2]) / t[1];

/** A shape type's adjust values as its preset's guides ({adj: "val N"}), from its MS-ODRAW
 *  properties (the type's defaults where unset), for a w x h shape; undefined for a type with
 *  no rule. */
export function docAdjust(spt: number, props: Map<number, number>, w: number, h: number): Record<string, string> | undefined {
  const rule = ADJ_RULES[spt];
  if (!rule) return undefined;
  const out: Record<string, string> = {};
  for (const [name, t] of Object.entries(rule.terms)) {
    const v = props.get(ADJ_PROP + t[0]);
    out[name] = `val ${Math.round(toGuide(t, v === undefined ? rule.def[t[0]]! : v | 0, w, h))}`;
  }
  return out;
}

/** The MS-ODRAW adjust properties ([id, value]) for a preset's guides on a w x h shape of type
 *  `spt`. A value that reads back as the guide it has now keeps its stored form (or stays unset),
 *  so an untouched shape keeps its bytes. */
export function msoAdjust(spt: number, prst: string, adj: Record<string, string> | undefined, props: Map<number, number>, w: number, h: number): [number, number | undefined][] {
  const rule = ADJ_RULES[spt];
  if (!rule || !PRESETS[prst]) return [];
  const cur = adjustValues(prst, adj ?? {});
  const out: [number, number | undefined][] = [];
  for (const [name, t] of Object.entries(rule.terms)) {
    const a = cur[name];
    if (a === undefined) continue;
    const id = ADJ_PROP + t[0], had = props.get(id);
    const was = Math.round(toGuide(t, had === undefined ? rule.def[t[0]]! : had | 0, w, h));
    out.push([id, Math.abs(was - a) <= 1 ? had : Math.round(toMso(t, a, w, h))]);
  }
  return out;
}
