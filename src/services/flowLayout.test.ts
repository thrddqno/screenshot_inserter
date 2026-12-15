import { describe, expect, it } from "vitest";
import { ArrayRowGrid, planFlowLayout, RowGridExhaustedError, spanEndRow } from "./flowLayout";
import { getEvidenceLayoutGroups, type LayoutAnchors, type LayoutImage } from "./layoutEngine";

const anchors: LayoutAnchors = {
  left: { left: 0, top: 0, width: 400, height: 0 },
  right: { left: 420, top: 0, width: 400, height: 0 },
  full: { left: 0, top: 0, width: 400, height: 0 },
};

const uniformGrid = (rows = 2000, height = 15) => new ArrayRowGrid(Array.from({ length: rows }, () => height));

const img = (name: string, moduleId: LayoutImage["moduleId"], sequence: number, extra: Partial<LayoutImage> = {}): LayoutImage => ({
  name,
  moduleId,
  sequence,
  naturalWidth: 400,
  naturalHeight: 150,
  caption: "",
  ...extra,
});

const plan = (
  images: LayoutImage[],
  options: { protectedRows?: number[]; protectedBands?: { top: number; bottom: number }[]; grid?: ArrayRowGrid; startRow?: number } = {},
) =>
  planFlowLayout({
    groups: getEvidenceLayoutGroups([...new Set(images.map((image) => image.moduleId))], images),
    anchors,
    startRow: options.startRow ?? 10,
    protectedRows: new Set(options.protectedRows ?? []),
    protectedBands: options.protectedBands,
    grid: options.grid ?? uniformGrid(),
  });

describe("flow layout", () => {
  it("snaps headings and images to row boundaries", () => {
    const result = plan([img("PDF1", "PDF_PAPER", 1), img("AFP1", "AFP", 2)]);
    expect(result.headings.map((heading) => [heading.text, heading.row, heading.columnIndex])).toEqual([
      ["PDF", 10, 0],
      ["AFP", 10, 5],
    ]);
    expect(result.images.map((image) => [image.name, image.row, image.top, image.left])).toEqual([
      ["PDF1", 11, 165, 0],
      ["AFP1", 11, 165, 420],
    ]);
  });

  it("keeps images aligned with headings when row heights vary", () => {
    const heights = Array.from({ length: 200 }, (_, index) => (index % 3 === 0 ? 42 : 15));
    const grid = new ArrayRowGrid(heights);
    const result = plan([img("PDF1", "PDF_PAPER", 1), img("AFP1", "AFP", 2)], { grid });
    const heading = result.headings[0];
    for (const image of result.images) {
      expect(image.row).toBe(heading.row + 1);
      expect(image.top).toBe(grid.top(heading.row + 1));
    }
  });

  it("skips user rows like text wrapping and leaves one blank row after them", () => {
    // Image is 150pt = 10 rows. Header at 10, image would cover 11..20; user content at row 15.
    const result = plan([img("PDF1", "PDF_PAPER", 1)], { protectedRows: [15, 16] });
    expect(result.headings[0].row).toBe(18);
    expect(result.images[0].row).toBe(19);
  });

  it("never covers user content with later rows of the same group", () => {
    const images = [img("G1", "GENERIC_SCREENSHOT", 1, { caption: "A" }), img("G2", "GENERIC_SCREENSHOT", 2, { caption: "A" })];
    images.forEach((image) => {
      image.genericGroupId = "g";
      image.genericGroupHeader = "A";
    });
    // First image rows 11..20, gap row 21, second would start at 22 -> 31. User note at row 25.
    const result = plan(images, { protectedRows: [25] });
    const second = result.images.find((image) => image.name === "G2")!;
    expect(second.row).toBe(27);
    const rowsCovered = (row: number) => Array.from({ length: 10 }, (_, offset) => row + offset);
    for (const image of result.images) expect(rowsCovered(image.row)).not.toContain(25);
  });

  it("does not move evidence when a user picture only touches its last row", () => {
    // Image rows 11..20 end at exactly 315pt; a user picture starting at 320 shares row 21 only.
    const result = plan([img("PDF1", "PDF_PAPER", 1)], { protectedBands: [{ top: 320, bottom: 500 }] });
    expect(result.images[0].row).toBe(11);
  });

  it("wraps evidence past an overlapping user picture", () => {
    const result = plan([img("PDF1", "PDF_PAPER", 1)], { protectedBands: [{ top: 200, bottom: 400 }] });
    // Band ends inside row 26 (390..405); one blank row, then heading at 28.
    expect(result.headings[0].row).toBe(28);
    expect(result.images[0].top).toBeGreaterThanOrEqual(400);
  });

  it("keeps a heading together with its first image row", () => {
    // Protected row directly under the heading slot forces both to move.
    const result = plan([img("INV1", "INVOICING", 1)], { protectedRows: [11] });
    expect(result.headings[0].row).toBe(13);
    expect(result.images[0].row).toBe(14);
  });

  it("places a header-only group and joins later screenshots to it", () => {
    const header = img("HDR", "GENERIC_SCREENSHOT", 1, {
      caption: "Login",
      headerOnly: true,
      genericGroupId: "header:1",
      genericGroupHeader: "Login",
    });
    const other = img("G2", "GENERIC_SCREENSHOT", 2, { caption: "Other", genericGroupId: "g2", genericGroupHeader: "Other" });
    const joined = img("G3", "GENERIC_SCREENSHOT", 3, { caption: "Login", genericGroupId: "header:1", genericGroupHeader: "Login" });
    const result = plan([header, other, joined]);
    expect(result.headings.map((heading) => [heading.text, heading.row])).toEqual([
      ["Login", 10],
      ["Other", 23],
    ]);
    expect(result.images.find((image) => image.name === "G3")!.row).toBe(11);
  });

  it("renders a header-only group alone as a single heading row", () => {
    const header = img("HDR", "GENERIC_SCREENSHOT", 1, {
      caption: "Setup",
      headerOnly: true,
      genericGroupId: "header:1",
      genericGroupHeader: "Setup",
    });
    const result = plan([header]);
    expect(result.headings).toHaveLength(1);
    expect(result.images).toHaveLength(0);
    expect(result.endRow).toBe(11);
  });

  it("is idempotent: planning twice yields the same rows", () => {
    const images = [img("PDF1", "PDF_PAPER", 1), img("AFP1", "AFP", 2), img("MCD", "MCD", 3)];
    expect(plan(images, { protectedRows: [30] })).toEqual(plan(images, { protectedRows: [30] }));
  });

  it("reports when more row metrics are needed", () => {
    expect(() => plan([img("PDF1", "PDF_PAPER", 1)], { grid: uniformGrid(12) })).toThrow(RowGridExhaustedError);
  });

  it("computes image spans across mixed row heights", () => {
    const grid = new ArrayRowGrid([10, 20, 30, 40]);
    expect(spanEndRow(grid, 0, 10)).toBe(0);
    expect(spanEndRow(grid, 0, 31)).toBe(2);
    expect(grid.rowAt(30)).toBe(2);
    expect(grid.rowAt(29)).toBe(1);
  });
});
