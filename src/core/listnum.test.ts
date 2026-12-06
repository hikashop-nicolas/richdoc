import { describe, expect, it } from "vitest";
import { renumberLists } from "./listnum";

describe("renumberLists", () => {
  it("restarts a deeper level after a higher one and formats each part", () => {
    const s0 = JSON.stringify({ l: 7, v: 0, s: 1, t: [[0, 0, 1], ". "] }).replace(/"/g, "&quot;");
    const s1 = JSON.stringify({ l: 7, v: 1, s: 1, t: [[0, 0, 1], ".", [1, 4, 1], ") "] }).replace(/"/g, "&quot;");
    const h = (s: string) => `<p data-rdoc-num="${s}"><span class="doc-numlabel">?</span>x</p>`;
    const root = document.createElement("div");
    root.innerHTML = h(s0) + h(s1) + h(s1) + h(s0) + h(s1);
    renumberLists(root);
    expect(Array.from(root.querySelectorAll(".doc-numlabel")).map((e) => e.textContent)).toEqual(["1. ", "1.a) ", "1.b) ", "2. ", "2.a) "]);
  });
});
