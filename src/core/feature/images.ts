// Image handling: click-to-select with a corner resize handle and a delete button (or the
// Delete/Backspace key), persisting the new size back into the run, plus inserting a new
// image from a file as an inline data-URL <img>. Extracted from the engine.
import { t } from "../i18n";
import { behindAt } from "./stacking";
import { bytesToBase64, imageSizePx } from "../util";
import { parseCrop, uncroppedUrl } from "../picture-look";

export interface ImagesDeps {
  wrap: HTMLElement;
  scroll: HTMLElement;
  regions: HTMLElement[];
  mark: () => void;
  getActiveEl: () => HTMLElement;
  /** Notified when the selected image changes (null = deselected), for the layout toolbar. */
  onSelect?: (img: HTMLImageElement | null) => void;
  /** The host's converter for pictures the document cannot keep as picked (see EditorOptions). */
  convertPicture?: (file: File) => Promise<{ name: string; bytes: Uint8Array; mime: string }>;
}

export function setupImages(deps: ImagesDeps) {
  const { wrap, scroll, regions, mark, getActiveEl, onSelect, convertPicture } = deps;

  /** A picked or dropped picture as a data URL, through the host's converter when there is one. */
  const pictureUrl = async (file: File): Promise<string | null> => {
    if (convertPicture) {
      try {
        const p = await convertPicture(file);
        return `data:${p.mime};base64,${bytesToBase64(p.bytes)}`;
      } catch {
        return null;
      }
    }
    return `data:${file.type};base64,${bytesToBase64(new Uint8Array(await file.arrayBuffer()))}`;
  };

  // Image select: click an image to select it, drag the corner handle to resize, and use
  // the delete button (top-right) or the Delete/Backspace key to remove it.
  let selImg: HTMLImageElement | null = null;
  const imgHandle = document.createElement("div");
  imgHandle.className = "docxedit-img-handle is-hidden";
  const imgDel = document.createElement("button");
  imgDel.type = "button";
  imgDel.className = "docxedit-img-del is-hidden";
  imgDel.textContent = "✕";
  imgDel.title = t("deleteImage");
  wrap.append(imgHandle, imgDel);
  const placeHandle = () => {
    if (!selImg || !wrap.contains(selImg)) {
      imgHandle.classList.add("is-hidden");
      imgDel.classList.add("is-hidden");
      return;
    }
    const ir = selImg.getBoundingClientRect();
    const wr = wrap.getBoundingClientRect();
    // positions are runtime-computed; they must follow the selected image
    imgHandle.style.left = `${ir.right - wr.left - 6}px`;
    imgHandle.style.top = `${ir.bottom - wr.top - 6}px`;
    imgHandle.classList.remove("is-hidden");
    imgDel.style.left = `${ir.right - wr.left - 11}px`;
    imgDel.style.top = `${ir.top - wr.top - 11}px`;
    imgDel.classList.remove("is-hidden");
  };
  const selectImg = (img: HTMLImageElement | null) => {
    if (selImg) selImg.classList.remove("sel");
    selImg = img;
    if (selImg) selImg.classList.add("sel");
    imgDel.title = t(selImg?.hasAttribute("data-rdoc-ole") ? "deleteObject" : "deleteImage");
    placeHandle();
    onSelect?.(selImg);
  };
  const deleteSelImg = () => {
    if (!selImg) return;
    selImg.remove();
    selImg = null;
    placeHandle();
    mark();
  };
  imgDel.addEventListener("mousedown", (e) => e.preventDefault());
  imgDel.addEventListener("click", (e) => {
    e.stopPropagation();
    deleteSelImg();
  });
  let afterResize = false; // the click that ends a pull on the handle keeps the picture selected
  wrap.addEventListener("click", (e) => {
    if (afterResize || (e.target as HTMLElement) === imgDel || (e.target as HTMLElement).closest?.(".rdoc-pop")) return; // a pull's end, the delete button, a bar panel
    let img = (e.target as HTMLElement).closest?.("img") as HTMLImageElement | null;
    // A picture behind the text is picked by a click on it between the letters.
    if (!img) { const b = behindAt(e.clientX, e.clientY, regions); if (b?.tagName === "IMG") img = b as HTMLImageElement; }
    selectImg(img && wrap.contains(img) ? img : null);
  });
  // The picture next to a collapsed caret, on the side an arrow key moves to.
  const pictureBeside = (forward: boolean): HTMLImageElement | null => {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || !sel.isCollapsed) return null;
    const r = sel.getRangeAt(0);
    let n: Node | null = r.startContainer;
    if (n.nodeType === 3) {
      const len = (n as Text).length;
      if (forward ? r.startOffset < len : r.startOffset > 0) return null;
      // Out of the inline wrappers (bold, a link...) the text ends in, never out of its block.
      while (n && !(forward ? n.nextSibling : n.previousSibling) && n.parentElement && /^(SPAN|B|I|U|S|STRONG|EM|A|SUB|SUP|FONT|MARK)$/.test(n.parentElement.tagName)) n = n.parentElement;
      n = n && (forward ? n.nextSibling : n.previousSibling);
    } else n = n.childNodes[forward ? r.startOffset : r.startOffset - 1] ?? null;
    const el = n?.nodeType === 1 ? (n as Element) : null;
    const img = el?.tagName === "IMG" ? (el as HTMLImageElement) : el?.querySelector<HTMLImageElement>(":scope > img");
    return img && el && (el.tagName === "IMG" || el.getAttribute("contenteditable") === "false") ? img : null;
  };
  for (const r of regions)
    r.addEventListener("keydown", (e) => {
      if (selImg && (e.key === "Delete" || e.key === "Backspace")) {
        e.preventDefault();
        deleteSelImg();
        return;
      }
      // Shift+arrow selects the picture beside the caret; Escape or a plain arrow lets it go.
      if (e.shiftKey && !e.altKey && !e.ctrlKey && !e.metaKey && (e.key === "ArrowRight" || e.key === "ArrowLeft")) {
        const img = selImg ? null : pictureBeside(e.key === "ArrowRight");
        if (img) { e.preventDefault(); selectImg(img); }
        return;
      }
      if (selImg && (e.key === "Escape" || e.key.startsWith("Arrow"))) selectImg(null);
    });
  scroll.addEventListener("scroll", placeHandle);
  // Persist a resize: new images use the width/height attributes; existing ones carry the
  // original drawing in data-docx-xml, so update its extent (EMU) to the new size.
  const persistImgSize = (img: HTMLImageElement) => {
    const xml = img.getAttribute("data-docx-xml");
    const w = Number(img.getAttribute("width")) || 0;
    const h = Number(img.getAttribute("height")) || 0;
    if (!xml || !w) return;
    try {
      const frag = new DOMParser().parseFromString(xml, "application/xml");
      for (const tag of ["wp:extent", "a:ext"]) {
        const el = frag.getElementsByTagName(tag)[0];
        if (el) {
          el.setAttribute("cx", String(Math.round(w * 9525)));
          el.setAttribute("cy", String(Math.round(h * 9525)));
        }
      }
      img.setAttribute("data-docx-xml", new XMLSerializer().serializeToString(frag.documentElement!));
    } catch {
      /* leave as-is */
    }
  };
  // The corner keeps the proportions; Shift frees an object's. Pointer events, so a finger can pull it too.
  imgHandle.addEventListener("pointerdown", (e) => {
    e.preventDefault();
    const img = selImg;
    if (!img) return;
    const startX = e.clientX, startY = e.clientY;
    const rect = img.getBoundingClientRect();
    const startW = rect.width || Number(img.getAttribute("width")) || 0;
    const startH = rect.height || Number(img.getAttribute("height")) || 0;
    const ratio = startH / startW || 1;
    const onMove = (ev: PointerEvent) => {
      const w = Math.max(16, Math.round(startW + (ev.clientX - startX)));
      const h = ev.shiftKey && img.hasAttribute("data-rdoc-ole") ? Math.max(16, Math.round(startH + (ev.clientY - startY))) : Math.round(w * ratio);
      img.setAttribute("width", String(w));
      img.setAttribute("height", String(h));
      placeHandle();
    };
    const onUp = () => {
      document.removeEventListener("pointermove", onMove);
      document.removeEventListener("pointerup", onUp);
      document.removeEventListener("pointercancel", onUp);
      persistImgSize(img);
      mark();
      afterResize = true;
      setTimeout(() => { afterResize = false; }, 0);
    };
    document.addEventListener("pointermove", onMove);
    document.addEventListener("pointerup", onUp);
    document.addEventListener("pointercancel", onUp);
  });

  // Dropping an image file onto the document inserts it at the drop point
  // (stopPropagation keeps a host's global "open this file" drop handler out).
  const insertAt = (file: File, x: number, y: number) => {
    void (async () => {
      const dataUrl = await pictureUrl(file);
      if (!dataUrl) return;
      const probe = new Image();
      probe.onload = () => {
        const maxW = 600;
        let w = probe.naturalWidth || 200;
        let h = probe.naturalHeight || 200;
        if (w > maxW) {
          h = Math.round((h * maxW) / w);
          w = maxW;
        }
        const img = document.createElement("img");
        img.src = dataUrl;
        img.setAttribute("width", String(w));
        img.setAttribute("height", String(h));
        const caret = document.caretRangeFromPoint?.(x, y);
        const range = caret ?? (() => {
          const r = document.createRange();
          r.selectNodeContents(getActiveEl());
          r.collapse(false);
          return r;
        })();
        range.collapse(true);
        range.insertNode(img);
        mark();
      };
      probe.src = dataUrl;
    })();
  };
  for (const r of regions) {
    r.addEventListener("dragover", (e) => {
      if ([...(e.dataTransfer?.items ?? [])].some((it) => it.kind === "file" && it.type.startsWith("image/"))) {
        e.preventDefault();
        e.stopPropagation();
      }
    });
    r.addEventListener("drop", (e) => {
      const file = [...(e.dataTransfer?.files ?? [])].find((f) => f.type.startsWith("image/"));
      if (!file) return;
      e.preventDefault();
      e.stopPropagation();
      insertAt(file, e.clientX, e.clientY);
    });
  }

  const insertImage = () => {
    const sel = window.getSelection();
    const savedRange = sel && sel.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
    const fileInput = document.createElement("input");
    fileInput.type = "file";
    fileInput.accept = convertPicture ? "image/*" : "image/png,image/jpeg,image/gif,image/bmp,image/webp";
    fileInput.addEventListener("change", async () => {
      const file = fileInput.files && fileInput.files[0];
      if (!file) return;
      const dataUrl = await pictureUrl(file);
      if (!dataUrl) return;
      const probe = new Image();
      probe.onload = () => {
        const maxW = 600;
        let w = probe.naturalWidth || 200;
        let h = probe.naturalHeight || 200;
        if (w > maxW) {
          h = Math.round((h * maxW) / w);
          w = maxW;
        }
        const img = document.createElement("img");
        img.src = dataUrl;
        img.setAttribute("width", String(w));
        img.setAttribute("height", String(h));
        const range = savedRange ?? (() => {
          const r = document.createRange();
          r.selectNodeContents(getActiveEl());
          r.collapse(false);
          return r;
        })();
        range.collapse(false);
        range.insertNode(img);
        range.setStartAfter(img);
        range.collapse(true);
        const s2 = window.getSelection();
        if (s2) {
          s2.removeAllRanges();
          s2.addRange(range);
        }
        mark();
      };
      probe.src = dataUrl;
    });
    fileInput.click();
  };

  /** A picture's own size in px: as the browser decoded it, else from its PNG / JPEG header. */
  const naturalSize = (img: HTMLImageElement): [number, number] => {
    // A cropped picture: the kept part of its own picture.
    const c = parseCrop(img.getAttribute("data-rdoc-crop"));
    const src = img.getAttribute("src") || "";
    if (img.naturalWidth && img.naturalHeight && uncroppedUrl(src) === src) return [img.naturalWidth, img.naturalHeight];
    const m = /^data:[^;,]+;base64,(.*)$/.exec(uncroppedUrl(src));
    if (!m) return img.naturalWidth && img.naturalHeight ? [img.naturalWidth, img.naturalHeight] : [0, 0];
    try {
      const bin = atob(m[1]!);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      const [w, h] = imageSizePx(bytes);
      return c ? [(w * (100 - c[0] - c[2])) / 100, (h * (100 - c[1] - c[3])) / 100] : [w, h];
    } catch {
      return [0, 0];
    }
  };
  const setSize = (img: HTMLImageElement, w: number, h: number) => {
    img.setAttribute("width", String(Math.max(1, Math.round(w))));
    img.setAttribute("height", String(Math.max(1, Math.round(h))));
    persistImgSize(img);
    placeHandle();
    mark();
  };
  /** Back to the picture's own size, narrowed to the text column when wider. */
  const resetSize = (img: HTMLImageElement) => {
    let [w, h] = naturalSize(img);
    if (!w || !h) return;
    const col = (img.closest(".docxedit-doc") as HTMLElement | null)?.clientWidth || 0;
    if (col && w > col) { h = (h * col) / w; w = col; }
    setSize(img, w, h);
  };
  /** Swap the picture for another, keeping its width, layout, alt text and caption; the
   *  format's stored picture goes so the new one is saved. */
  const replacePicture = async (img: HTMLImageElement, file: File) => {
    const url = await pictureUrl(file);
    if (!url) return;
    const w = Number(img.getAttribute("width")) || img.getBoundingClientRect().width || 0;
    img.src = url;
    for (const a of ["data-docx-xml", "data-odt-xml", "data-doc-pic", "data-doc-blip", "data-doc-size", "data-rdoc-link", "data-rdoc-nodata", "data-rdoc-inline-only", "data-rdoc-size", "data-rdoc-crop"]) img.removeAttribute(a);
    const [nw, nh] = naturalSize(img);
    if (nw && nh) setSize(img, w || nw, ((w || nw) * nh) / nw);
    else { placeHandle(); mark(); }
  };
  const pickReplacement = (img: HTMLImageElement) => {
    const fileInput = document.createElement("input");
    fileInput.type = "file";
    fileInput.accept = convertPicture ? "image/*" : "image/png,image/jpeg,image/gif,image/bmp,image/webp";
    fileInput.addEventListener("change", () => {
      const file = fileInput.files && fileInput.files[0];
      if (file) void replacePicture(img, file);
    });
    fileInput.click();
  };

  return { insertImage, repositionHandles: placeHandle, resetSize, replacePicture, pickReplacement, setSize };
}
