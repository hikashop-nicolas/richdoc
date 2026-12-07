// Minimal, self-contained MS-CFB (Compound File Binary / OLE2) reader and writer, enough
// for Word 97-2003 `.doc` files. No dependency (richdoc keeps only fflate + temml).
//
// Reader: parses any well-formed compound file (regular + mini streams) into a map of
// stream name -> bytes. Writer: builds a compound file from named streams, keeping every
// stream in regular 512-byte sectors (padded to >= the 4096 mini cutoff) so no mini FAT is
// needed, which mirrors what macOS `textutil` emits and what Word/LibreOffice accept.

const SECTOR = 512;
const MINI_CUTOFF = 4096;
const ENDOFCHAIN = 0xfffffffe;
const FREESECT = 0xffffffff;
const FATSECT = 0xfffffffd;
const SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

/** True if the bytes start with the CFB / OLE2 magic (so it may be a legacy .doc). */
export function isCfb(bytes: Uint8Array): boolean {
  return SIGNATURE.every((b, i) => bytes[i] === b);
}

// ---------------------------------------------------------------------------
// Reader
// ---------------------------------------------------------------------------

function openCfb(bytes: Uint8Array) {
  if (!isCfb(bytes)) throw new Error("not a compound file");
  if (bytes.length < 512) throw new Error("not a compound file: truncated header");
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  // A damaged file points past its end: such a sector reads as free, as if never written.
  const u32 = (o: number) => (o >= 0 && o + 4 <= bytes.length ? dv.getUint32(o, true) : FREESECT);
  const sectorSize = dv.getUint16(30, true) === 12 ? 4096 : 512; // the only two sizes allowed
  const miniSize = 64;
  const numFatSec = dv.getUint32(44, true);
  const firstDirSec = dv.getUint32(48, true);
  const miniCutoff = dv.getUint32(56, true);
  const firstMiniFat = dv.getUint32(60, true);
  const firstDifat = dv.getUint32(68, true);
  const off = (s: number) => (s + 1) * sectorSize;

  // DIFAT: 109 entries in the header, then any DIFAT-sector chain.
  const difat: number[] = [];
  for (let i = 0; i < 109; i++) {
    const s = dv.getUint32(76 + i * 4, true);
    if (s !== FREESECT) difat.push(s);
  }
  let ds = firstDifat;
  const perDifat = sectorSize / 4 - 1;
  const seenDifat = new Set<number>();
  while (ds < FATSECT && off(ds) < bytes.length && !seenDifat.has(ds)) {
    seenDifat.add(ds);
    for (let i = 0; i < perDifat; i++) {
      const s = u32(off(ds) + i * 4);
      if (s !== FREESECT) difat.push(s);
    }
    ds = u32(off(ds) + perDifat * 4);
  }

  // FAT.
  const fat: number[] = [];
  for (const s of difat.slice(0, numFatSec)) {
    for (let i = 0; i < sectorSize / 4; i++) fat.push(u32(off(s) + i * 4));
  }
  const chain = (start: number): number[] => {
    const out: number[] = [];
    const seen = new Set<number>();
    const max = Math.ceil(bytes.length / sectorSize);
    let s = start;
    // A looping or overlong chain (a damaged FAT) stops where it repeats or outgrows the file.
    while (s < FATSECT && s < fat.length && !seen.has(s) && out.length < max) {
      seen.add(s);
      out.push(s);
      s = fat[s];
    }
    return out;
  };
  const readRegular = (start: number, size: number): Uint8Array => {
    const secs = chain(start);
    const out = new Uint8Array(secs.length * sectorSize);
    let o = 0;
    for (const s of secs) {
      out.set(bytes.subarray(off(s), off(s) + sectorSize), o);
      o += sectorSize;
    }
    return out.subarray(0, size);
  };

  // Directory entries. The directory is a red-black tree, not a flat list: a linear scan of the
  // 128-byte slots also picks up streams nested inside storages (e.g. an embedded OLE object's own
  // "WordDocument" / "1Table" under an ObjectPool), which for a .doc must NOT shadow the top-level
  // streams. Walk from the root's child instead and resolve each name to its shallowest entry
  // (top-level wins), while still surfacing uniquely-named nested streams (e.g. "Equation Native").
  const dir = readRegular(firstDirSec, chain(firstDirSec).length * sectorSize);
  const ddv = new DataView(dir.buffer, dir.byteOffset, dir.byteLength);
  const slot = (i: number) => {
    const b = i * 128;
    if (b < 0 || b + 128 > dir.length) return null;
    const nlen = ddv.getUint16(b + 64, true);
    let name = "";
    for (let j = 0; j < Math.max(0, nlen - 2); j += 2) name += String.fromCharCode(dir[b + j] | (dir[b + j + 1] << 8));
    return {
      type: dir[b + 66],
      name,
      left: ddv.getUint32(b + 68, true),
      right: ddv.getUint32(b + 72, true),
      child: ddv.getUint32(b + 76, true),
      start: ddv.getUint32(b + 116, true),
      size: ddv.getUint32(b + 120, true),
      clsid: dir.slice(b + 80, b + 96),
    };
  };
  const root = slot(0); // the Root Entry is always directory slot 0
  const rootStart = root?.start ?? 0;
  const rootSize = root?.size ?? 0;

  // Mini stream (owned by the root entry) + mini FAT.
  const miniStream = readRegular(rootStart, rootSize);
  const miniFat: number[] = [];
  {
    for (const s of chain(firstMiniFat)) {
      for (let i = 0; i < sectorSize / 4; i++) miniFat.push(u32(off(s) + i * 4));
    }
  }
  const readMini = (start: number, size: number): Uint8Array => {
    const out = new Uint8Array(Math.ceil(Math.min(size, miniStream.length) / miniSize) * miniSize || miniSize);
    let o = 0;
    let s = start;
    const seen = new Set<number>();
    while (s < FATSECT && s * miniSize < miniStream.length && o < out.length && !seen.has(s)) {
      seen.add(s);
      out.set(miniStream.subarray(s * miniSize, (s + 1) * miniSize), o);
      o += miniSize;
      s = miniFat[s];
    }
    return out.subarray(0, size);
  };

  const read = (e: { start: number; size: number }): Uint8Array => (e.size < miniCutoff ? readMini(e.start, e.size) : readRegular(e.start, e.size));
  return { slot, root, read };
}

export function readCfb(bytes: Uint8Array): Map<string, Uint8Array> {
  const { slot, root, read } = openCfb(bytes);
  // In-order tree walk from the root's child; recurse into storages so nested streams are still
  // reachable, but track depth (0 = direct child of root) so the shallowest wins per name.
  const best = new Map<string, { start: number; size: number; depth: number }>();
  const seen = new Set<number>();
  const walk = (i: number, depth: number): void => {
    if (i >= FATSECT || seen.has(i)) return;
    seen.add(i);
    const e = slot(i);
    if (!e) return;
    walk(e.left, depth);
    if (e.type === 2) {
      const prev = best.get(e.name);
      if (!prev || depth < prev.depth) best.set(e.name, { start: e.start, size: e.size, depth });
    } else if (e.type === 1 && e.child < FATSECT) {
      walk(e.child, depth + 1);
    }
    walk(e.right, depth);
  };
  if (root && root.child < FATSECT) walk(root.child, 0);

  const result = new Map<string, Uint8Array>();
  for (const [name, e] of best) {
    result.set(name, read(e));
  }
  return result;
}

/** A storage (directory) of a compound file with its CLSID and children, read in full. */
export interface CfbStorage {
  name: string;
  clsid?: Uint8Array; // 16 bytes
  children: (CfbInput | CfbStorage)[];
}

/** The storage at `path` (e.g. ["ObjectPool", "_123"]) with everything under it, or null. */
export function readCfbStorage(bytes: Uint8Array, path: string[]): CfbStorage | null {
  const { slot, root, read } = openCfb(bytes);
  const siblings = (first: number): number[] => {
    const out: number[] = [];
    const seen = new Set<number>();
    const go = (i: number): void => {
      if (i >= FATSECT || seen.has(i) || out.length > 4096) return;
      seen.add(i);
      const e = slot(i);
      if (!e) return;
      go(e.left);
      out.push(i);
      go(e.right);
    };
    go(first);
    return out;
  };
  const build = (i: number, depth: number): CfbStorage => {
    const e = slot(i)!;
    const children: (CfbInput | CfbStorage)[] = [];
    if (depth < 8) for (const c of siblings(e.child)) {
      const ce = slot(c)!;
      if (ce.type === 2) children.push({ name: ce.name, data: read(ce).slice() });
      else if (ce.type === 1) children.push(build(c, depth + 1));
    }
    return { name: e.name, clsid: e.clsid, children };
  };
  let cur = 0;
  for (const name of path) {
    const e = slot(cur);
    if (!e || e.child >= FATSECT) return null;
    const hit = siblings(e.child).find((i) => slot(i)?.type === 1 && slot(i)!.name === name);
    if (hit === undefined) return null;
    cur = hit;
  }
  return root && cur ? build(cur, 0) : null;
}

// ---------------------------------------------------------------------------
// Writer
// ---------------------------------------------------------------------------

// CFB directory ordering: by UTF-16 name length, then by uppercased code units.
function nameLess(a: string, b: string): boolean {
  if (a.length !== b.length) return a.length < b.length;
  const ua = a.toUpperCase();
  const ub = b.toUpperCase();
  return ua < ub ? true : ua > ub ? false : a < b;
}

export interface CfbInput {
  name: string;
  data: Uint8Array;
}

/** Build a compound file from named top-level streams (all placed in regular sectors) plus
 * optional storages carried as they were (their small streams go in the mini stream). */
export function writeCfb(streams: CfbInput[], storages: CfbStorage[] = []): Uint8Array {
  // Top-level streams are padded to whole sectors and to at least the mini cutoff so they never
  // need the mini stream. Streams inside storages keep their exact size (small ones go mini).
  interface Entry {
    name: string;
    type: number; // 1 storage, 2 stream
    clsid?: Uint8Array;
    data?: Uint8Array; // stream bytes as stored (padded for top-level streams)
    size: number;
    mini: boolean;
    start: number;
    kids: number[]; // child entry indices (storages)
  }
  const entries: Entry[] = [{ name: "Root Entry", type: 5, size: 0, mini: false, start: ENDOFCHAIN, kids: [] }];
  for (const s of streams) {
    const paddedLen = Math.max(MINI_CUTOFF, Math.ceil(s.data.length / SECTOR) * SECTOR) || MINI_CUTOFF;
    const padded = new Uint8Array(paddedLen);
    padded.set(s.data);
    entries[0].kids.push(entries.length);
    entries.push({ name: s.name, type: 2, data: padded, size: paddedLen, mini: false, start: 0, kids: [] });
  }
  const addStorage = (st: CfbStorage, parent: number): void => {
    const idx = entries.length;
    entries[parent].kids.push(idx);
    entries.push({ name: st.name, type: 1, clsid: st.clsid, size: 0, mini: false, start: 0, kids: [] });
    for (const c of st.children) {
      if ("children" in c) addStorage(c, idx);
      else {
        entries[idx].kids.push(entries.length);
        entries.push({ name: c.name, type: 2, data: c.data, size: c.data.length, mini: c.data.length < MINI_CUTOFF, start: 0, kids: [] });
      }
    }
  };
  for (const st of storages) addStorage(st, 0);

  // Regular sectors: every non-mini stream in entry order, then the mini stream container.
  let sector = 0;
  for (const e of entries) {
    if (e.type !== 2 || e.mini) continue;
    e.start = e.size ? sector : ENDOFCHAIN;
    sector += Math.ceil(e.size / SECTOR);
  }
  const miniParts: Entry[] = entries.filter((e) => e.type === 2 && e.mini);
  let miniSectors = 0;
  for (const e of miniParts) {
    e.start = e.size ? miniSectors : ENDOFCHAIN;
    miniSectors += Math.ceil(e.size / 64);
  }
  const miniStreamLen = miniSectors * 64;
  const miniStreamStart = sector;
  const miniStreamSectors = Math.ceil(miniStreamLen / SECTOR);
  sector += miniStreamSectors;
  const miniFatStart = sector;
  const miniFatSectors = Math.ceil(miniSectors / (SECTOR / 4));
  sector += miniFatSectors;
  const dataSectors = sector;

  // Directory: 4 entries per sector.
  const dirEntryCount = entries.length;
  const dirSectorCount = Math.ceil(dirEntryCount / (SECTOR / 128));
  const dirStartSector = dataSectors;

  // One FAT sector covers 128 sector entries (512/4). Iterate until it stabilises.
  // Past 109 FAT sectors the rest are listed in DIFAT sectors (127 entries + a next link each).
  let fatSectorCount = 1;
  let difatCount = 0;
  for (;;) {
    const total = dataSectors + dirSectorCount + fatSectorCount + difatCount;
    const need = Math.ceil(total / (SECTOR / 4));
    const needDifat = Math.max(0, Math.ceil((need - 109) / (SECTOR / 4 - 1)));
    if (need <= fatSectorCount && needDifat <= difatCount) break;
    fatSectorCount = Math.max(need, fatSectorCount);
    difatCount = Math.max(needDifat, difatCount);
  }
  const fatStartSector = dirStartSector + dirSectorCount;
  const difatStartSector = fatStartSector + fatSectorCount;
  const totalSectors = dataSectors + dirSectorCount + fatSectorCount + difatCount;

  // FAT array.
  const fat = new Uint32Array(fatSectorCount * (SECTOR / 4)).fill(FREESECT);
  const linkChain = (start: number, count: number): void => {
    for (let i = 0; i < count; i++) fat[start + i] = i === count - 1 ? ENDOFCHAIN : start + i + 1;
  };
  for (const e of entries) if (e.type === 2 && !e.mini && e.size) linkChain(e.start, Math.ceil(e.size / SECTOR));
  if (miniStreamSectors) linkChain(miniStreamStart, miniStreamSectors);
  if (miniFatSectors) linkChain(miniFatStart, miniFatSectors);
  linkChain(dirStartSector, dirSectorCount);
  for (let i = 0; i < fatSectorCount; i++) fat[fatStartSector + i] = FATSECT;
  for (let i = 0; i < difatCount; i++) fat[difatStartSector + i] = 0xfffffffc; // DIFSECT
  const miniFat = new Uint32Array(miniFatSectors * (SECTOR / 4)).fill(FREESECT);
  for (const e of miniParts) {
    const n = Math.ceil(e.size / 64);
    for (let i = 0; i < n; i++) miniFat[e.start + i] = i === n - 1 ? ENDOFCHAIN : e.start + i + 1;
  }
  if (miniStreamLen) { entries[0].start = miniStreamStart; entries[0].size = miniStreamLen; }

  // Directory entries: each storage's children form a balanced BST in CFB name order.
  const dirBuf = new Uint8Array(dirSectorCount * SECTOR);
  const ddv = new DataView(dirBuf.buffer);
  const NOSTREAM = 0xffffffff;
  const left = new Array(dirEntryCount).fill(NOSTREAM);
  const right = new Array(dirEntryCount).fill(NOSTREAM);
  const child = new Array(dirEntryCount).fill(NOSTREAM);
  for (let p = 0; p < entries.length; p++) {
    const kids = entries[p].kids;
    if (!kids.length) continue;
    const order = [...kids].sort((a, b) => (nameLess(entries[a].name, entries[b].name) ? -1 : 1));
    const buildTree = (lo: number, hi: number): number => {
      if (lo > hi) return NOSTREAM;
      const mid = (lo + hi) >> 1;
      const idx = order[mid];
      left[idx] = buildTree(lo, mid - 1);
      right[idx] = buildTree(mid + 1, hi);
      return idx;
    };
    child[p] = buildTree(0, order.length - 1);
  }

  const writeEntry = (i: number, e: Entry): void => {
    const base = i * 128;
    const name = e.name;
    for (let j = 0; j < name.length && j < 31; j++) {
      dirBuf[base + j * 2] = name.charCodeAt(j) & 0xff;
      dirBuf[base + j * 2 + 1] = (name.charCodeAt(j) >> 8) & 0xff;
    }
    ddv.setUint16(base + 64, (Math.min(name.length, 31) + 1) * 2, true); // name length incl. null
    dirBuf[base + 66] = e.type;
    dirBuf[base + 67] = 1; // colour: black
    ddv.setUint32(base + 68, left[i], true);
    ddv.setUint32(base + 72, right[i], true);
    ddv.setUint32(base + 76, child[i], true);
    if (e.clsid?.length === 16) dirBuf.set(e.clsid, base + 80);
    ddv.setUint32(base + 116, e.type === 1 ? 0 : e.start, true);
    ddv.setUint32(base + 120, e.type === 1 ? 0 : e.size, true);
    // size high dword (offset 124) stays 0.
  };
  entries.forEach((e, i) => writeEntry(i, e));
  // Unused directory entries: type 0, all pointers NOSTREAM.
  for (let i = dirEntryCount; i < dirSectorCount * (SECTOR / 128); i++) {
    ddv.setUint32(i * 128 + 68, NOSTREAM, true);
    ddv.setUint32(i * 128 + 72, NOSTREAM, true);
    ddv.setUint32(i * 128 + 76, NOSTREAM, true);
  }

  // Assemble: header + all sectors.
  const out = new Uint8Array((totalSectors + 1) * SECTOR);
  const odv = new DataView(out.buffer);
  out.set(SIGNATURE, 0);
  odv.setUint16(24, 0x003e, true); // minor version
  odv.setUint16(26, 0x0003, true); // major version 3 (512-byte sectors)
  odv.setUint16(28, 0xfffe, true); // byte order
  odv.setUint16(30, 9, true); // sector shift
  odv.setUint16(32, 6, true); // mini sector shift
  odv.setUint32(44, fatSectorCount, true);
  odv.setUint32(48, dirStartSector, true);
  odv.setUint32(56, MINI_CUTOFF, true);
  odv.setUint32(60, miniFatSectors ? miniFatStart : ENDOFCHAIN, true); // first mini FAT sector
  odv.setUint32(64, miniFatSectors, true); // number of mini FAT sectors
  odv.setUint32(68, difatCount ? difatStartSector : ENDOFCHAIN, true); // first DIFAT sector
  odv.setUint32(72, difatCount, true); // number of DIFAT sectors
  for (let i = 0; i < 109; i++) odv.setUint32(76 + i * 4, i < fatSectorCount ? fatStartSector + i : FREESECT, true);

  const sectorAt = (s: number) => SECTOR + s * SECTOR;
  for (const e of entries) if (e.type === 2 && !e.mini && e.size) out.set(e.data!, sectorAt(e.start));
  for (const e of miniParts) if (e.size) out.set(e.data!, sectorAt(miniStreamStart) + e.start * 64);
  if (miniFatSectors) out.set(new Uint8Array(miniFat.buffer), sectorAt(miniFatStart));
  out.set(dirBuf, sectorAt(dirStartSector));
  // FAT sectors.
  const fatBytes = new Uint8Array(fat.buffer, 0, fatSectorCount * SECTOR);
  out.set(fatBytes, sectorAt(fatStartSector));
  for (let d = 0; d < difatCount; d++) {
    const base = sectorAt(difatStartSector + d);
    for (let j = 0; j < SECTOR / 4 - 1; j++) {
      const k = 109 + d * (SECTOR / 4 - 1) + j;
      odv.setUint32(base + j * 4, k < fatSectorCount ? fatStartSector + k : FREESECT, true);
    }
    odv.setUint32(base + SECTOR - 4, d + 1 < difatCount ? difatStartSector + d + 1 : ENDOFCHAIN, true);
  }
  return out;
}

/** The entries directly under the root storage: name and whether it is a storage. */
export function cfbRootEntries(bytes: Uint8Array): { name: string; storage: boolean }[] {
  const { slot, root } = openCfb(bytes);
  const out: { name: string; storage: boolean }[] = [];
  const seen = new Set<number>();
  const go = (i: number): void => {
    if (i >= FATSECT || seen.has(i) || out.length > 4096) return;
    seen.add(i);
    const e = slot(i);
    if (!e) return;
    go(e.left);
    if (e.type === 1 || e.type === 2) out.push({ name: e.name, storage: e.type === 1 });
    go(e.right);
  };
  if (root) go(root.child);
  return out;
}
