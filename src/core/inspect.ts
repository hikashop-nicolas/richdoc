// What a file is before an editor tries to read it: its format, and why it cannot be opened
// (password-protected, another format under a Word name) so a host or the banner can say so.
import { strFromU8, unzipSync } from "fflate";
import { cfbRootEntries, isCfb, readCfb } from "../adapters/doc/cfb";
import { isWord2 } from "../adapters/doc/fib";
import { isFlatOdtBytes } from "../adapters/odt/flat";
import type { DocumentInfo, EditorFormat, ReadProblem } from "./types";

const head = (b: Uint8Array, n = 1024): string =>
  new TextDecoder("latin1").decode(b.subarray(0, n)).replace(/^(﻿|ï»¿)/, "").trimStart();

/** A flat (single XML) OpenDocument text file (.fodt). */
export const isFlatOdt = isFlatOdtBytes;

// Non-Word content carried under a document name, by its first bytes.
function foreign(b: Uint8Array): string | undefined {
  const h = head(b);
  if (h.startsWith("{\\rtf")) return "RTF";
  if (h.startsWith("%PDF")) return "PDF";
  if (b[0] === 0xff && h.startsWith("\xffWPC")) return "WordPerfect";
  if (h.startsWith("<")) {
    if (/w:wordDocument|schemas\.microsoft\.com\/office\/word\/2003|<\?mso-application[^>]*Word/.test(h)) return "Word 2003 XML (WordprocessingML)";
    if (/<html[\s>]|<!doctype html/i.test(h)) return "HTML";
    if (/<office:document[\s>]/.test(h)) return "OpenDocument (flat XML)";
    return "XML";
  }
  return undefined;
}

function inspectCfb(bytes: Uint8Array): DocumentInfo {
  let names: string[];
  try {
    names = cfbRootEntries(bytes).map((e) => e.name);
  } catch {
    return { format: "doc", problem: { kind: "damaged" } };
  }
  // An encrypted .docx/.odt-like package (ECMA-376 Agile/Standard encryption) is a compound file.
  if (names.includes("EncryptedPackage") || names.includes("EncryptionInfo")) return { format: "docx", problem: { kind: "encrypted" } };
  if (!names.includes("WordDocument")) {
    const other = names.includes("Workbook") || names.includes("Book") ? "Excel" : names.includes("PowerPoint Document") ? "PowerPoint" : names.includes("__substg1.0_0037001F") || names.some((n) => n.startsWith("__substg1.0_")) ? "Outlook message" : undefined;
    return { format: null, problem: other ? { kind: "unsupported", format: other } : { kind: "damaged" } };
  }
  try {
    const wd = readCfb(bytes).get("WordDocument");
    if (wd && ((wd[11] ?? 0) & 1) === 1) return { format: "doc", problem: { kind: "encrypted" } };
  } catch {
    return { format: "doc", problem: { kind: "damaged" } };
  }
  return { format: "doc" };
}

function inspectZip(bytes: Uint8Array): DocumentInfo | undefined {
  let files: Record<string, Uint8Array>;
  try {
    // Only the few small parts that say what the package is.
    files = unzipSync(bytes, { filter: (f) => f.name === "mimetype" || f.name === "META-INF/manifest.xml" || f.name === "[Content_Types].xml" });
  } catch {
    return undefined;
  }
  const mt = files["mimetype"] ? strFromU8(files["mimetype"]).trim() : "";
  if (mt) {
    if (!mt.includes("opendocument.text")) {
      const kind = mt.includes("spreadsheet") ? "OpenDocument spreadsheet" : mt.includes("presentation") ? "OpenDocument presentation" : mt.includes("epub") ? "EPUB" : mt;
      return { format: null, problem: { kind: "unsupported", format: kind } };
    }
    const man = files["META-INF/manifest.xml"];
    if (man && /encryption-data/.test(strFromU8(man))) return { format: "odt", problem: { kind: "encrypted" } };
    return { format: "odt" };
  }
  const ct = files["[Content_Types].xml"] ? strFromU8(files["[Content_Types].xml"]) : "";
  if (/spreadsheetml/.test(ct) && !/wordprocessingml/.test(ct)) return { format: null, problem: { kind: "unsupported", format: "Excel" } };
  if (/presentationml/.test(ct) && !/wordprocessingml/.test(ct)) return { format: null, problem: { kind: "unsupported", format: "PowerPoint" } };
  return { format: "docx" };
}

/** Say what a file is and, when it cannot be opened, why. Cheap: reads only a few small parts. */
export function inspectDocument(bytes: Uint8Array): DocumentInfo {
  if (isCfb(bytes)) return inspectCfb(bytes);
  if (isWord2(bytes)) return { format: "doc" };
  if (bytes[0] === 0x50 && bytes[1] === 0x4b) return inspectZip(bytes) ?? { format: "docx", problem: { kind: "damaged" } };
  if (isFlatOdt(bytes)) return { format: "odt", flat: true };
  const other = foreign(bytes);
  return { format: null, problem: other ? { kind: "unsupported", format: other } : { kind: "damaged" } };
}

/** Why `bytes` failed to read as `expected`: encrypted, another format, or damaged. */
export function classifyReadFailure(bytes: Uint8Array, expected?: EditorFormat): ReadProblem {
  let info: DocumentInfo;
  try {
    info = inspectDocument(bytes);
  } catch {
    return { kind: "damaged" };
  }
  if (info.problem) return info.problem;
  // Readable as another of our formats: the file name lies about it.
  if (expected && info.format && info.format !== expected) return { kind: "unsupported", format: info.format === "odt" ? "OpenDocument text" : info.format === "doc" ? "Word 97-2003" : "Word (.docx)" };
  return { kind: "damaged" };
}
