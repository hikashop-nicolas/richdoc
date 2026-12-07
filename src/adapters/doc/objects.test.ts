import { gunzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { readCfb, readCfbStorage, writeCfb } from "./cfb";
import { docToParts, extractImageHtml } from "./read";
import { htmlToDoc } from "./write";
import { DRAWN_SHAPES_DOC_GZ_B64, GROUP_SHAPES_DOC_GZ_B64, PICTURES_DOC_GZ_B64, STORY_OBJECTS_DOC_GZ_B64 } from "./objects.fixture";
import { EQUATION_DOC_GZ_B64 } from "./textbox.fixture";

const gunzip = (b64: string) => gunzipSync(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)));
const save = (bytes: Uint8Array, body: string) => {
  const p = docToParts(bytes);
  return htmlToDoc(body, p.page, p.notes, [], { header: p.header, footer: p.footer, ...(p.hfExtra ?? {}) }, { source: bytes });
};
const raws = (html: string) => [...html.matchAll(/data-doc-pic="([^"]+)"/g)].map((m) => m[1]);

describe("cfb storages", () => {
  it("writes and reads back nested storages with their CLSID and exact stream sizes", () => {
    const clsid = Uint8Array.from({ length: 16 }, (_, i) => i + 1);
    const small = Uint8Array.from([1, 2, 3, 4, 5]);
    const big = Uint8Array.from({ length: 5000 }, (_, i) => i & 0xff);
    const out = writeCfb([{ name: "WordDocument", data: Uint8Array.from([9, 9]) }], [
      { name: "ObjectPool", children: [{ name: "_42", clsid, children: [{ name: "\x01Ole", data: small }, { name: "CONTENTS", data: big }] }] },
    ]);
    const st = readCfbStorage(out, ["ObjectPool", "_42"])!;
    expect(st).not.toBeNull();
    expect([...st.clsid!]).toEqual([...clsid]);
    const get = (n: string) => st.children.find((c) => c.name === n) as { data: Uint8Array };
    expect([...get("\x01Ole").data]).toEqual([...small]);
    expect([...get("CONTENTS").data]).toEqual([...big]);
    expect(readCfb(out).get("WordDocument")!.subarray(0, 2)).toEqual(Uint8Array.from([9, 9]));
    expect(readCfbStorage(out, ["ObjectPool", "_43"])).toBeNull();
  });
});

describe("cfb large files", () => {
  it("lists FAT sectors past the header's 109 in DIFAT sectors (output over 7 MB)", () => {
    const big = new Uint8Array(9 * 1024 * 1024);
    for (let i = 0; i < big.length; i += 4096) big[i] = (i >> 12) & 0xff;
    big[big.length - 1] = 0x5a;
    const out = writeCfb([{ name: "WordDocument", data: Uint8Array.from([1]) }, { name: "Data", data: big }]);
    const dv = new DataView(out.buffer);
    expect(dv.getUint32(44, true)).toBeGreaterThan(109);
    expect(dv.getUint32(72, true)).toBeGreaterThan(0);
    const back = readCfb(out).get("Data")!;
    expect(back.length).toBe(big.length);
    expect(back[big.length - 1]).toBe(0x5a);
    expect(back[8 * 1024 * 1024]).toBe(big[8 * 1024 * 1024]);
  });
});

describe("doc pictures the browser cannot draw", () => {
  const bytes = gunzip(PICTURES_DOC_GZ_B64);

  it("keeps a WMF picture as a sized placeholder that is written back byte for byte", () => {
    const body = docToParts(bytes).body;
    expect(body).toMatch(/Metafile here: <span class="doc-pic" data-doc-pic="[^"]+"[^>]*width:\d+px;height:\d+px/);
    const before = raws(body);
    expect(before.length).toBe(2); // the WMF placeholder and the PNG <img>
    const after = raws(docToParts(save(bytes, body.replace("Metafile here:", "Metafile here (edited):"))).body);
    expect(after).toEqual(before);
  });

  it("saves a picture the user resized with its new size, not its old one", () => {
    const body = docToParts(bytes).body.replace(/(<img src="data:image\/png[^>]*) width="\d+" height="\d+"/, '$1 width="40" height="40"');
    expect(body).toContain('width="40" height="40"');
    const out = docToParts(save(bytes, body)).body;
    expect(out).toContain('<img src="data:image/png');
    expect(out).toContain('width="40" height="40"');
    expect(raws(out)[1]).not.toBe(raws(docToParts(bytes).body)[1]);
  });

  it("reads a first-page footer that holds only a picture", () => {
    expect(docToParts(bytes).hfExtra?.firstFooter).toContain("<img ");
  });

  it("shows a DIB blip as a bitmap", () => {
    // PICF (68 bytes) + empty shape container + BSE holding a 1x1 24-bit DIB blip.
    const dib = [40, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 24, 0, ...new Array(24).fill(0), 0, 0, 255, 0];
    const blip = [0x80, 0x7a, 0x1f, 0xf0, ...le32(17 + dib.length), ...new Array(17).fill(0), ...dib];
    const bse = [0x02, 0x00, 0x07, 0xf0, ...le32(36 + blip.length), ...new Array(36).fill(0), ...blip];
    const sp = [0x0f, 0x00, 0x04, 0xf0, 0, 0, 0, 0];
    const picf = new Array(68).fill(0);
    const total = 68 + sp.length + bse.length;
    picf.splice(0, 8, ...le32(total), 68, 0, 0x64, 0);
    picf.splice(28, 8, 0xdc, 0x05, 0xdc, 0x05, 0xe8, 0x03, 0xe8, 0x03); // 1500 x 1500 twips at 100%
    const html = extractImageHtml(Uint8Array.from([...picf, ...sp, ...bse]), 0)!;
    expect(html).toMatch(/^<img src="data:image\/bmp;base64,Qk/);
  });
});

describe("doc embedded objects", () => {
  const bytes = gunzip(EQUATION_DOC_GZ_B64);

  it("carries an embedded equation object and its storage through an edit", () => {
    const body = docToParts(bytes).body;
    const id = /data-doc-ole="(\d+)"/.exec(body)?.[1];
    expect(id).toBeTruthy();
    expect(body).toMatch(/<span class="doc-ole"[^>]*data-doc-pic="[^"]+"[^>]*><span class="docx-eq"/);
    const out = save(bytes, body.replace("The formula is", "The formula (edited) is"));
    const st = readCfbStorage(out, ["ObjectPool", `_${id}`]);
    expect(st?.children.some((c) => c.name === "Equation Native")).toBe(true);
    const back = docToParts(out).body;
    expect(back).toContain(`data-doc-ole="${id}"`);
    expect(back).toContain("<msup><mi>x</mi><mn>2</mn></msup>");
    expect(raws(back)).toEqual(raws(body));
  });

  it("writes an equation the user re-edited as a new Equation Native stream and preview in the same object", () => {
    const body = docToParts(bytes).body;
    const id = /data-doc-ole="(\d+)"/.exec(body)![1];
    const edited = body.replace(/<span class="docx-eq" data-rdoc-eq contenteditable="false">[\s\S]*?<\/math><\/span>/, '<span class="docx-eq" data-rdoc-eq data-latex="y_k" contenteditable="false"><math xmlns="http://www.w3.org/1998/Math/MathML"><msub><mi>y</mi><mi>k</mi></msub></math></span>');
    const out = save(bytes, edited);
    const before = readCfbStorage(bytes, ["ObjectPool", `_${id}`])!, after = readCfbStorage(out, ["ObjectPool", `_${id}`])!;
    const stream = (st: typeof before, name: string) => (st.children.find((c) => c.name === name) as { data: Uint8Array }).data;
    expect(stream(after, "\x01CompObj")).toEqual(stream(before, "\x01CompObj"));
    expect(stream(after, "Equation Native")).not.toEqual(stream(before, "Equation Native"));
    const back = docToParts(out).body;
    expect(back).toContain(`data-doc-ole="${id}"`);
    expect(back).toContain("<msub><mi>y</mi><mi>k</mi></msub>");
    expect(back).not.toContain("x2+1");
    // a new preview: an EMF blip in place of the stored one
    expect(raws(back)[0]).not.toEqual(raws(body)[0]);
    const pic = Uint8Array.from(atob(raws(back)[0]), (c) => c.charCodeAt(0));
    expect(Array.from(pic).some((b, i) => b === 0x1a && pic[i + 1] === 0xf0)).toBe(true);
  });

  it("keeps an untouched equation's whole storage byte for byte", () => {
    const body = docToParts(bytes).body;
    const id = /data-doc-ole="(\d+)"/.exec(body)![1];
    const out = save(bytes, body);
    const a = readCfbStorage(bytes, ["ObjectPool", `_${id}`])!, b = readCfbStorage(out, ["ObjectPool", `_${id}`])!;
    expect(b.children.map((c) => [c.name, Array.from((c as { data: Uint8Array }).data)])).toEqual(a.children.map((c) => [c.name, Array.from((c as { data: Uint8Array }).data)]));
  });

  it("writes a new equation as an Equation 3.0 object with an id of its own", () => {
    const body = docToParts(bytes).body.replace("here.", 'here <span class="docx-eq" data-rdoc-eq data-latex="a" contenteditable="false"><math xmlns="http://www.w3.org/1998/Math/MathML"><mi>a</mi></math></span>.');
    const out = save(bytes, body);
    const kids = readCfbStorage(out, ["ObjectPool"])!.children;
    expect(kids).toHaveLength(2);
    expect(new Set(kids.map((k) => k.name)).size).toBe(2);
    const fresh = kids.find((k) => !body.includes(`data-doc-ole="${k.name.slice(1)}"`)) as { clsid?: Uint8Array; children: { name: string }[] };
    expect(fresh.clsid?.[0]).toBe(0x02);
    expect(fresh.children.map((c) => c.name)).toContain("Equation Native");
    const back = docToParts(out).body;
    expect((back.match(/data-doc-ole-eq/g) ?? []).length).toBe(2);
    expect(back).toContain("<mi>a</mi>");
  });
});

describe("doc embedded objects in notes and headers", () => {
  it("keeps the whole object, not only its preview, in a footnote and in the header", () => {
    const bytes = gunzip(STORY_OBJECTS_DOC_GZ_B64);
    const p = docToParts(bytes);
    const note = p.notes![0]!.html, header = p.header!;
    const idOf = (h: string) => /data-doc-ole="(\d+)"/.exec(h)?.[1];
    expect(note).toContain("<msup><mi>a</mi><mn>3</mn></msup>");
    expect(header).toContain("<msup><mi>b</mi><mn>4</mn></msup>");
    const ids = [idOf(note), idOf(header)];
    expect(ids.every(Boolean)).toBe(true);
    const out = save(bytes, p.body);
    for (const id of ids) expect(readCfbStorage(out, ["ObjectPool", `_${id}`])?.children.some((c) => c.name === "Equation Native")).toBe(true);
    const back = docToParts(out);
    expect(idOf(back.notes![0]!.html)).toBe(ids[0]);
    expect(back.notes![0]!.html).toContain("<mi>a</mi>");
    expect(idOf(back.header!)).toBe(ids[1]);
  });
});

describe("doc vector shapes", () => {
  const bytes = gunzip(DRAWN_SHAPES_DOC_GZ_B64);

  it("reads a plain rectangle and an arrow as editable shapes, still carried on save", () => {
    const body = docToParts(bytes).body;
    const shapes = [...body.matchAll(/<span class="docx-shape" contenteditable="false" data-doc-shape="([^"]+)"([^>]*)><span class="docx-shape-box"([^>]*)>(.*?)<\/span><\/span>/g)];
    expect(shapes.length).toBe(2);
    const [rect, line] = shapes;
    // 3cm x 2cm, red with a blue outline, kept clear of the text above and below.
    expect(rect![2]).toContain('data-shape-prst="rect" data-shape-wrap="topbottom"');
    expect(rect![3]).toContain('style="width:113.33px;height:75.53px;background-color:#ff0000;border:1.85px solid #0000ff"');
    expect(line![2]).toContain('data-shape-prst="line" data-shape-tail="triangle med med"');
    expect(line![4]).toContain('stroke="#00aa00"');
    expect(line![4]).toMatch(/data-head="solid" fill="#00aa00"/); // the end arrowhead
    expect(body).toMatch(/<p class="docx-float-anchor">/);
    // Untouched, the shapes are written back byte for byte (shape ids aside: FSPA and FSP spid, renumbered on write).
    const again = docToParts(htmlToDoc(body)).body;
    const strip = (h: string) => [...h.matchAll(/data-doc-shape="([^"]+)"/g)].map((m) => { const b = Uint8Array.from(atob(m[1]!), (c) => c.charCodeAt(0)); b.fill(0, 0, 4); b.fill(0, 42, 46); return Array.from(b).join(); });
    expect(strip(again)).toEqual(strip(body));
    expect(again.replace(/data-doc-shape="[^"]+"/g, "")).toBe(body.replace(/data-doc-shape="[^"]+"/g, ""));
  });
});

describe("doc grouped and page-placed shapes", () => {
  const bytes = gunzip(GROUP_SHAPES_DOC_GZ_B64);
  const shapeIn = (html: string, text: string) => new RegExp(`<span class="docx-shape" contenteditable="false" data-doc-shape="([^"]+)" data-doc-art="1"[^>]*><span class="docx-shape-box"[^>]*><span class="rdoc-shape-art">(<svg(?:(?!</svg>).)*</svg>)</span></span></span>${text}`).exec(html);

  it("reads a group of shapes as a shape that moves and sizes, carried on save, each member drawn in the group's frame", () => {
    const body = docToParts(bytes).body;
    const m = shapeIn(body, "Group here\\.");
    expect(m).toBeTruthy();
    expect(atob(m![1]).charCodeAt(26 + 2)).toBe(0x03); // an F003 group container
    expect(m![2]).toMatch(/fill="#00ff00"/);
    expect(m![2]).toMatch(/<g transform="translate\(113\.4,0\)"><path d="M0,37\.73 C[^"]*" fill="#ff0000"/); // the ellipse, 3cm right of the rectangle
    const again = docToParts(htmlToDoc(body)).body;
    expect(shapeIn(again, "Group here\\.")?.[2]).toBe(m![2]);
  });

  it("takes a wrapped page-relative shape's alignment from its place in the text column", () => {
    const body = docToParts(bytes).body;
    expect(body).toMatch(/<span class="docx-shape"[^>]*data-shape-wrap="topbottom" data-shape-align="center"[^>]*><span class="docx-shape-box" style="width:75\.53px;height:37\.73px;background-color:#ffcc00[^"]*"><span class="docx-shape-body"[^>]*><span class="docx-tb-p"[^>]*><br><\/span><\/span><\/span><\/span>Page shape\./);
  });
});

function le32(n: number): number[] {
  return [n & 0xff, (n >> 8) & 0xff, (n >> 16) & 0xff, (n >>> 24) & 0xff];
}

describe("doc metafile pictures", () => {
  it("draws a WMF picture inside its box instead of a dashed placeholder", () => {
    const body = docToParts(gunzip(PICTURES_DOC_GZ_B64)).body;
    const span = body.match(/Metafile here: (<span class="doc-pic"[^>]*>)<img src="data:image\/svg\+xml;charset=utf-8,([^"]+)"/);
    expect(span).not.toBeNull();
    expect(span![1]).not.toContain("dashed");
    expect(decodeURIComponent(span![2]!)).toMatch(/<path d="M100 100L900 100L900 900L100 900Z" fill="#ff0000"/);
  });

  it("keeps the dashed box when the metafile cannot be read", () => {
    const raw = Uint8Array.from(atob(raws(docToParts(gunzip(PICTURES_DOC_GZ_B64)).body)[0]!), (c) => c.charCodeAt(0));
    let at = -1;
    for (let i = 68; i + 8 < raw.length; i++) if (raw[i + 2] === 0x1b && raw[i + 3] === 0xf0) { at = i; break; }
    expect(at).toBeGreaterThan(0);
    raw.fill(0, at + 8 + 16 + 34); // the WMF records after the uid and metafile header
    const html = extractImageHtml(raw, 0)!;
    expect(html).toContain("dashed");
    expect(html).not.toContain("<img");
  });
});
