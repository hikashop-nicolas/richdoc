// Legacy form fields (FORMDROPDOWN / FORMCHECKBOX): their state lives in the Data stream as a
// NilPICFAndBinData (lcb, cbHeader, 62 ignored bytes) whose payload is an FFData.

export interface FormField {
  kind: "dropdown" | "checkbox" | "text";
  display: string; // what Word shows: the chosen entry, or a box glyph
  raw: Uint8Array; // the whole NilPICFAndBinData, carried back unchanged on save
}

export function parseFormField(data: Uint8Array | undefined, off: number): FormField | null {
  if (!data || off + 78 > data.length) return null;
  const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const lcb = dv.getUint32(off, true);
  if (lcb < 78 || off + lcb > data.length || dv.getUint16(off + 4, true) !== 0x44) return null;
  let p = off + 68; // FFData
  const bits = dv.getUint16(p + 4, true);
  const type = bits & 3;
  const res = (bits >> 2) & 0x1f;
  p += 10;
  const xstz = (): string => {
    const n = dv.getUint16(p, true);
    let s = "";
    for (let i = 0; i < n; i++) s += String.fromCharCode(dv.getUint16(p + 2 + i * 2, true));
    p += 2 + n * 2 + 2;
    return s;
  };
  try {
    xstz(); // name
    if (type === 0) xstz(); // default text
    let def = 0;
    if (type === 1 || type === 2) { def = dv.getUint16(p, true); p += 2; }
    for (let k = 0; k < 5; k++) xstz(); // format, help, status, entry and exit macros
    const pick = res === 25 ? def : res; // 25: the default applies
    const raw = data.slice(off, off + lcb);
    if (type === 1) return { kind: "checkbox", display: pick ? "☒" : "☐", raw };
    if (type !== 2) return { kind: "text", display: "", raw };
    const entries: string[] = [];
    if (dv.getUint16(p, true) === 0xffff) {
      const n = dv.getUint16(p + 2, true);
      p += 6;
      for (let i = 0; i < n; i++) {
        const cch = dv.getUint16(p, true);
        let s = "";
        for (let k = 0; k < cch; k++) s += String.fromCharCode(dv.getUint16(p + 2 + k * 2, true));
        entries.push(s);
        p += 2 + cch * 2;
      }
    }
    return { kind: "dropdown", display: entries[pick] ?? entries[0] ?? "", raw };
  } catch {
    return null;
  }
}
