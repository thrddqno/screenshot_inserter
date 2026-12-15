import { EVIDENCE_MODULES } from "../config/evidenceModules";
import type { GenericSide, ModuleId } from "../types/evidence";
import type { EvidenceLayoutGroup, LayoutAnchors } from "./layoutEngine";

/**
 * Row-snapped "text wrap" layout.
 *
 * Every heading and every image starts exactly on a worksheet row boundary, so headings
 * (cells) and pictures (shapes) can never drift apart. Rows that hold user content are
 * protected: evidence never covers them and simply continues after them, the same way
 * Word wraps text around a picture. The planner is pure; Excel I/O lives in excelService.
 */

export interface RowGrid {
  /** Absolute top (points) of a row. */
  top(rowIndex: number): number;
  /** Height (points) of a row. Hidden rows report 0. */
  height(rowIndex: number): number;
}

/** Thrown when the planner needs rows beyond what the grid has loaded. */
export class RowGridExhaustedError extends Error {
  constructor(readonly neededRow: number) {
    super(`Row metrics needed through row ${neededRow + 1}.`);
    this.name = "RowGridExhaustedError";
  }
}

export const MAX_ROW_INDEX = 1_048_575;

/** Simple in-memory grid backed by arrays; throws RowGridExhaustedError past its end. */
export class ArrayRowGrid implements RowGrid {
  private readonly tops: number[] = [];

  constructor(
    private readonly heights: number[],
    firstTop = 0,
  ) {
    let cursor = firstTop;
    for (const height of heights) {
      this.tops.push(cursor);
      cursor += height;
    }
    this.tops.push(cursor);
  }

  get loadedRowCount(): number {
    return this.heights.length;
  }

  top(rowIndex: number): number {
    if (rowIndex < 0) return 0;
    if (rowIndex > this.heights.length) throw new RowGridExhaustedError(rowIndex);
    return this.tops[rowIndex];
  }

  height(rowIndex: number): number {
    if (rowIndex < 0) return 0;
    if (rowIndex >= this.heights.length) throw new RowGridExhaustedError(rowIndex);
    return this.heights[rowIndex];
  }

  /** Index of the row that contains `top` (rows are [top, top + height)). */
  rowAt(top: number): number {
    if (top <= 0) return 0;
    let low = 0;
    let high = this.heights.length - 1;
    if (high < 0 || top >= this.tops[this.heights.length]) {
      throw new RowGridExhaustedError(this.heights.length);
    }
    while (low < high) {
      const middle = (low + high + 1) >> 1;
      if (this.tops[middle] <= top + 0.01) low = middle;
      else high = middle - 1;
    }
    return low;
  }

  /** Last row touched by something spanning [top, bottom). */
  lastRowCovering(top: number, bottom: number): number {
    const first = this.rowAt(top);
    if (bottom <= top) return first;
    return Math.max(first, this.rowAt(Math.max(top, bottom - 0.5)));
  }
}

export interface FlowSpacing {
  /** Blank rows between image rows inside one group. */
  rowGap: number;
  /** Blank rows between groups. */
  groupGap: number;
  /** Blank rows kept below user content before evidence continues. */
  protectedGap: number;
}

export const DEFAULT_FLOW_SPACING: FlowSpacing = { rowGap: 1, groupGap: 2, protectedGap: 1 };

export interface FlowImageInput {
  name: string;
  moduleId: ModuleId;
  side?: GenericSide;
  width: number;
  height: number;
  preserveSize?: boolean;
}

export interface FlowImagePlacement {
  name: string;
  moduleId: ModuleId;
  groupKey: string;
  row: number;
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface FlowHeadingPlacement {
  groupKey: string;
  moduleId: ModuleId;
  text: string;
  row: number;
  columnIndex: 0 | 5;
}

export interface FlowPlan {
  images: FlowImagePlacement[];
  headings: FlowHeadingPlacement[];
  /** First row after the managed block. */
  endRow: number;
}

export interface FlowInput {
  groups: readonly EvidenceLayoutGroup[];
  anchors: LayoutAnchors;
  startRow: number;
  /** Rows that must never be covered (user values and formulas). */
  protectedRows: ReadonlySet<number>;
  /** Point ranges that must never be overlapped (unmanaged pictures and shapes). */
  protectedBands?: readonly PointBand[];
  grid: RowGrid;
  spacing?: FlowSpacing;
  /** Current sizes for images whose size must be preserved (converted evidence). */
  sizeOverrides?: ReadonlyMap<string, { width: number; height: number }>;
}

const slotFor = (moduleId: ModuleId, side: GenericSide | undefined): "left" | "right" | "full" =>
  moduleId === "GENERIC_SCREENSHOT" ? side ?? "left" : EVIDENCE_MODULES[moduleId].placement;

const headingColumnFor = (moduleId: ModuleId): 0 | 5 =>
  moduleId !== "GENERIC_SCREENSHOT" && EVIDENCE_MODULES[moduleId].placement === "right" ? 5 : 0;

/** Last row covered by something of `height` points starting at the top of `row`. */
export const spanEndRow = (grid: RowGrid, row: number, height: number): number => {
  if (height <= 0) return row;
  const bottom = grid.top(row) + height - 0.5;
  let end = row;
  while (end < MAX_ROW_INDEX && grid.top(end) + grid.height(end) <= bottom) end += 1;
  return end;
};

export interface PointBand {
  top: number;
  bottom: number;
}

interface BlockExtent {
  /** Last row the block touches. */
  end: number;
  /** Exact bottom of the block in points. */
  bottom: number;
}

/**
 * Finds the first row >= `from` where a block does not touch a protected row (user cells)
 * and does not overlap a protected point band (user shapes). Evidence continues
 * `protectedGap` rows after whatever blocked it, like text wrapping around a picture.
 */
const findClearRow = (
  from: number,
  extent: (row: number) => BlockExtent,
  grid: RowGrid,
  protectedRows: ReadonlySet<number>,
  protectedBands: readonly PointBand[],
  protectedGap: number,
): number => {
  let row = from;
  for (let guard = 0; guard < 100_000; guard += 1) {
    if (row > MAX_ROW_INDEX) throw new Error("The worksheet has no free rows left for evidence.");
    const { end, bottom } = extent(row);
    let next = -1;
    for (let candidate = row; candidate <= end; candidate += 1) {
      if (protectedRows.has(candidate)) {
        let after = candidate;
        while (protectedRows.has(after + 1)) after += 1;
        next = after + 1 + protectedGap;
        break;
      }
    }
    if (next < 0) {
      const top = grid.top(row);
      const band = protectedBands.find((candidate) => top < candidate.bottom - 0.5 && bottom > candidate.top + 0.5);
      if (band) {
        let bandEnd = row;
        while (grid.top(bandEnd) + grid.height(bandEnd) < band.bottom - 0.5) bandEnd += 1;
        next = bandEnd + 1 + protectedGap;
      }
    }
    if (next < 0) return row;
    row = Math.max(row + 1, next);
  }
  throw new Error("Could not find free worksheet rows for evidence.");
};

export const planFlowLayout = ({
  groups,
  anchors,
  startRow,
  protectedRows,
  protectedBands = [],
  grid,
  spacing = DEFAULT_FLOW_SPACING,
  sizeOverrides,
}: FlowInput): FlowPlan => {
  const images: FlowImagePlacement[] = [];
  const headings: FlowHeadingPlacement[] = [];
  let cursor = Math.max(0, startRow);
  let placedAnything = false;

  const sizeOf = (image: { name: string; moduleId: ModuleId; side?: GenericSide; naturalWidth: number; naturalHeight: number }) => {
    const override = sizeOverrides?.get(image.name);
    if (override) return override;
    const anchor = anchors[slotFor(image.moduleId, image.side)];
    if (image.naturalWidth <= 0 || image.naturalHeight <= 0) throw new Error("Image dimensions must be positive.");
    return { width: anchor.width, height: image.naturalHeight * (anchor.width / image.naturalWidth) };
  };

  for (const group of groups) {
    if (placedAnything) cursor += spacing.groupGap;
    const headingModules = [...new Set(group.moduleIds)].filter((moduleId) =>
      moduleId === "GENERIC_SCREENSHOT"
        ? Boolean(group.genericHeading)
        : EVIDENCE_MODULES[moduleId].showHeading,
    );
    const hasHeading = headingModules.length > 0;
    const rows = group.rows.map((row) => row.map((image) => ({ image, size: sizeOf(image) })));
    const rowHeight = (row: (typeof rows)[number]) => Math.max(0, ...row.map(({ size }) => size.height));
    if (!hasHeading && rows.length === 0) continue;

    for (let rowIndex = 0; rowIndex < rows.length || (rowIndex === 0 && hasHeading); rowIndex += 1) {
      const row = rows[rowIndex];
      const withHeading = rowIndex === 0 && hasHeading;
      const imageOffset = withHeading ? 1 : 0;
      const extent = (candidate: number): BlockExtent => {
        if (!row || row.length === 0) {
          return { end: candidate, bottom: grid.top(candidate) + grid.height(candidate) };
        }
        const imageTop = candidate + imageOffset;
        const height = rowHeight(row);
        return { end: spanEndRow(grid, imageTop, height), bottom: grid.top(imageTop) + height };
      };
      const blockRow = findClearRow(cursor, extent, grid, protectedRows, protectedBands, spacing.protectedGap);

      if (withHeading) {
        for (const moduleId of headingModules) {
          headings.push({
            groupKey: group.key,
            moduleId,
            text: moduleId === "GENERIC_SCREENSHOT"
              ? group.genericHeading ?? ""
              : EVIDENCE_MODULES[moduleId].headingText,
            row: blockRow,
            columnIndex: headingColumnFor(moduleId),
          });
        }
      }
      const imageRow = blockRow + imageOffset;
      if (row && row.length > 0) {
        for (const { image, size } of row) {
          const anchor = anchors[slotFor(image.moduleId, image.side)];
          images.push({
            name: image.name,
            moduleId: image.moduleId,
            groupKey: group.key,
            row: imageRow,
            left: anchor.left,
            top: grid.top(imageRow),
            width: size.width,
            height: size.height,
          });
        }
      }
      const end = Math.max(blockRow, extent(blockRow).end);
      const isLast = rowIndex >= rows.length - 1;
      cursor = end + 1 + (isLast ? 0 : spacing.rowGap);
      placedAnything = true;
    }
  }

  return { images, headings, endRow: cursor };
};
