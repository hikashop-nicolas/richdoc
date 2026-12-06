// Metafile blips (EMF 0xF01A / WMF 0xF01B) in a .doc: unwrapped and drawn by the shared player.
import { inflateSync, unzlibSync } from "fflate";
import { metafileToSvgUrl } from "../docx/metafile";

/** The picture of a metafile blip's record data as an SVG data URL, or null when it cannot be
 *  read or draws nothing. */
export function metafileBlipUrl(type: number, inst: number, data: Uint8Array): string | null {
  if (type !== 0xf01a && type !== 0xf01b) return null;
  try {
    const h = inst & 1 ? 32 : 16; // one or two 16-byte uids, then the 34-byte metafile header
    if (data.length < h + 34) return null;
    const cbSave = new DataView(data.buffer, data.byteOffset, data.byteLength).getUint32(h + 28, true);
    let mf = data.subarray(h + 34, Math.min(data.length, h + 34 + cbSave));
    if (data[h + 32] === 0) {
      try { mf = unzlibSync(mf); } catch { mf = inflateSync(mf); }
    }
    return metafileToSvgUrl(mf) ?? null;
  } catch {
    return null;
  }
}
