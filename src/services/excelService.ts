import { EVIDENCE_MODULES } from "../config/evidenceModules";
import { LAYOUT_CONFIG } from "../config/layoutProfiles";
import { isTestTypeId, TEST_TYPE_PROFILES } from "../config/testTypeProfiles";
import type {
  EvidenceStatus,
  ExistingEvidencePictureCandidate,
  ExistingEvidenceConversionResult,
  ExistingEvidenceScan,
  ExistingHeaderReference,
  GenericSide,
  ModuleId,
  PendingImage,
  ScenarioContext,
  ScenarioReadResult,
  TestTypeId,
  WorkbookPictureReference,
} from "../types/evidence";
import { createPendingImage } from "./imageValidation";
import { discoverScenario, findSummaryScenarioColumn, isSummaryWorksheet } from "./workbookDiscovery";
import {
  arrangementScope,
  loadSheetGroupOrder,
  normalizeGroupOrder,
  saveSheetGroupOrder,
} from "./evidenceArrangement";
import {
  getEvidenceGroups,
  getEvidenceLayoutGroups,
  type EvidenceGroupDescriptor,
  type LayoutAnchors,
  type LayoutImage,
} from "./layoutEngine";
import {
  ArrayRowGrid,
  DEFAULT_FLOW_SPACING,
  MAX_ROW_INDEX,
  planFlowLayout,
  RowGridExhaustedError,
  type FlowPlan,
  type PointBand,
} from "./flowLayout";
import {
  formatHeadingCell,
  loadHeadingStyle,
  NO_FILL,
  normalizeHeadingFill,
  saveHeadingStyle,
  type HeadingStyle,
} from "./headingStyle";
import {
  headerEntriesFor,
  headerOnlyGroupId,
  headerOnlyName,
  headerSequencesForScenario,
  loadHeaderOnlyStore,
  saveHeaderOnlyStore,
  type HeaderOnlyEntry,
} from "./headerStore";
import {
  captionShapeName,
  imageShapeName,
  isManagedShapeName,
  nextEvidenceSequence,
  parseImageShapeName,
  scenarioKey,
} from "./shapeNames";

const STATUS_TAB_COLORS: Record<Exclude<EvidenceStatus, "UNCHANGED">, string> = {
  "PASS/FAIL": "#FFC000",
  FAIL: "#FF0000",
  PASS: "#00B050",
};
const DISCOVERED_STATUS_ADDRESS = /^[A-P](?:[1-9]|1[0-2])$/;
const CAPTION_MAXIMUM_LENGTH = 500;
const MANAGED_METADATA_VERSION = 6;
const GENERIC_GROUP_ID = /^[A-Za-z0-9:_-]{1,100}$/;
const CONVERSION_JOURNAL_KEY = "testEvidenceInserter.conversionJournal";
const ARRANGEMENT_JOURNAL_KEY = "testEvidenceInserter.arrangementJournal";

interface ManagedHeadingMetadata {
  address: string;
  text: string;
  rangeAddress?: string;
  origin?: "generated" | "adopted";
  columnCount?: 1 | 4;
  formula?: string;
  /** Fill this header was given ("#RRGGBB" or "none"); each header keeps its own color. */
  fill?: string;
}

interface ManagedShapeMetadata {
  version: number;
  testTypeId: TestTypeId;
  caption: string;
  side?: GenericSide;
  genericGroupId?: string;
  genericGroupHeader?: string;
  heading?: ManagedHeadingMetadata;
  conversionId?: string;
  sourceShapeId?: string;
  conversionKind?: "headed" | "headerless";
  unitId?: string;
}

interface ConversionJournalItem {
  shapeId: string;
  sourceName: string;
  targetName: string;
  sequence: number;
  side: GenericSide;
  left: number;
  top: number;
  width: number;
  height: number;
}

interface ConversionJournal {
  version: 1;
  conversionId: string;
  worksheetId: string;
  worksheetName: string;
  scenarioId: string;
  testTypeId: TestTypeId;
  moduleId: ModuleId;
  headerRowIndex: number;
  headerColumnIndex: 0 | 5;
  headerText: string;
  headerless?: boolean;
  items: ConversionJournalItem[];
}

interface ArrangementJournal {
  version: 1;
  worksheetName: string;
  scenarioId: string;
  testTypeId: TestTypeId;
  requestedOrder: string[] | null;
}

const parseArrangementJournal = (value: unknown): ArrangementJournal | undefined => {
  if (!value || typeof value !== "object") return undefined;
  const journal = value as Partial<ArrangementJournal>;
  const order = journal.requestedOrder === null ? null : normalizeGroupOrder(journal.requestedOrder);
  if (
    journal.version !== 1 ||
    typeof journal.worksheetName !== "string" ||
    typeof journal.scenarioId !== "string" ||
    !isTestTypeId(journal.testTypeId) ||
    (journal.requestedOrder !== null && !order)
  ) return undefined;
  return { ...journal, requestedOrder: order } as ArrangementJournal;
};

const parseConversionJournal = (value: unknown): ConversionJournal | undefined => {
  if (!value || typeof value !== "object") return undefined;
  const journal = value as Partial<ConversionJournal>;
  if (
    journal.version !== 1 ||
    typeof journal.conversionId !== "string" ||
    journal.conversionId.length > 100 ||
    typeof journal.worksheetId !== "string" ||
    typeof journal.worksheetName !== "string" ||
    typeof journal.scenarioId !== "string" ||
    !isTestTypeId(journal.testTypeId) ||
    !journal.moduleId ||
    !TEST_TYPE_PROFILES[journal.testTypeId].moduleIds.includes(journal.moduleId) ||
    (!journal.headerless && !Number.isInteger(journal.headerRowIndex)) ||
    (!journal.headerless && journal.headerColumnIndex !== 0 && journal.headerColumnIndex !== 5) ||
    (!journal.headerless && typeof journal.headerText !== "string") ||
    !Array.isArray(journal.items) ||
    journal.items.length === 0 ||
    journal.items.length > 200
  ) return undefined;
  const items = journal.items.filter((item): item is ConversionJournalItem =>
    Boolean(
      item &&
      typeof item.shapeId === "string" && item.shapeId.length <= 255 &&
      typeof item.sourceName === "string" && item.sourceName.length <= 255 &&
      typeof item.targetName === "string" && item.targetName.length <= 255 &&
      Number.isInteger(item.sequence) && item.sequence > 0 &&
      (item.side === "left" || item.side === "right") &&
      [item.left, item.top, item.width, item.height].every(Number.isFinite),
    ));
  return items.length === journal.items.length ? journal as ConversionJournal : undefined;
};

const isGenericSide = (value: unknown): value is GenericSide => value === "left" || value === "right";

const isGenericGroupId = (value: unknown): value is string =>
  typeof value === "string" && GENERIC_GROUP_ID.test(value);

const isManagedHeadingAddress = (value: unknown): value is string => {
  if (typeof value !== "string") return false;
  const match = /^[AF]([1-9]\d{0,6})$/.exec(value);
  return Boolean(match && Number(match[1]) <= 1_048_576);
};

const parseManagedMetadata = (
  description: string,
  moduleId: ModuleId,
): ManagedShapeMetadata => {
  if (description.length > 4_000) {
    return legacyManagedMetadata(description, moduleId);
  }
  try {
    const value = JSON.parse(description) as Partial<ManagedShapeMetadata>;
    if (
      (value.version === 1 || value.version === 2 || value.version === 3 || value.version === 4 || value.version === 5 || value.version === MANAGED_METADATA_VERSION) &&
      typeof value.caption === "string" &&
      value.caption.length <= CAPTION_MAXIMUM_LENGTH
    ) {
      const testTypeId =
        value.version === 1 ? "SOA" : isTestTypeId(value.testTypeId) ? value.testTypeId : undefined;
      if (!testTypeId) return legacyManagedMetadata(description, moduleId);
      const heading = value.heading;
      return {
        version: MANAGED_METADATA_VERSION,
        testTypeId,
        caption: moduleId === "GENERIC_SCREENSHOT" ? value.caption : "",
        side:
          moduleId === "GENERIC_SCREENSHOT" && value.version >= 3 && isGenericSide(value.side)
            ? value.side
            : moduleId === "GENERIC_SCREENSHOT"
              ? "left"
              : undefined,
        genericGroupId:
          moduleId === "GENERIC_SCREENSHOT" &&
          value.version >= 4 &&
          isGenericGroupId(value.genericGroupId) &&
          typeof value.genericGroupHeader === "string" &&
          value.genericGroupHeader.length <= CAPTION_MAXIMUM_LENGTH
            ? value.genericGroupId
            : undefined,
        genericGroupHeader:
          moduleId === "GENERIC_SCREENSHOT" &&
          value.version >= 4 &&
          isGenericGroupId(value.genericGroupId) &&
          typeof value.genericGroupHeader === "string" &&
          value.genericGroupHeader.length <= CAPTION_MAXIMUM_LENGTH
            ? value.genericGroupHeader
            : undefined,
        heading:
          heading &&
          isManagedHeadingAddress(heading.address) &&
          typeof heading.text === "string" &&
          heading.text.length <= CAPTION_MAXIMUM_LENGTH
            ? {
                address: heading.address,
                text: heading.text,
                rangeAddress: typeof heading.rangeAddress === "string" ? heading.rangeAddress : undefined,
                origin: heading.origin === "adopted" ? "adopted" : heading.origin === "generated" ? "generated" : undefined,
                columnCount: heading.columnCount === 1 || heading.columnCount === 4 ? heading.columnCount : undefined,
                formula: typeof heading.formula === "string" && heading.formula.length <= 1_000
                  ? heading.formula
                  : undefined,
                fill: normalizeHeadingFill(heading.fill),
              }
            : undefined,
        conversionId: typeof value.conversionId === "string" && value.conversionId.length <= 100
          ? value.conversionId
          : undefined,
        sourceShapeId: typeof value.sourceShapeId === "string" && value.sourceShapeId.length <= 255
          ? value.sourceShapeId
          : undefined,
        conversionKind: value.conversionKind === "headed" || value.conversionKind === "headerless"
          ? value.conversionKind
          : value.conversionId
            ? value.heading ? "headed" : "headerless"
            : undefined,
        unitId: typeof value.unitId === "string" && value.unitId.length <= 150
          ? value.unitId
          : value.conversionId,
      };
    }
  } catch {
    // Older add-in versions stored a plain caption in alt text.
  }
  return legacyManagedMetadata(description, moduleId);
};

const legacyManagedMetadata = (
  description: string,
  moduleId: ModuleId,
): ManagedShapeMetadata => ({
    version: MANAGED_METADATA_VERSION,
    testTypeId: "SOA",
    caption: moduleId === "GENERIC_SCREENSHOT" ? description.slice(0, CAPTION_MAXIMUM_LENGTH) : "",
    side: moduleId === "GENERIC_SCREENSHOT" ? "left" : undefined,
  });

const hasManagedHeading = (moduleId: ModuleId, metadata: ManagedShapeMetadata): boolean => {
  if (metadata.heading) return true;
  if (moduleId === "GENERIC_SCREENSHOT") return metadata.caption !== "";
  return EVIDENCE_MODULES[moduleId].showHeading;
};

interface GenericGroupState {
  id: string;
  header: string;
  lastSequence: number;
}

const resolveGenericGroups = (
  images: LayoutImage[],
  metadataByName: Map<string, ManagedShapeMetadata>,
  newImageName?: string,
): void => {
  const ordered = [...images].sort((first, second) => first.sequence - second.sequence);
  const groups = new Map<string, GenericGroupState>();
  let latestGenericGroup: GenericGroupState | undefined;
  let currentLegacyGroup: GenericGroupState | undefined;

  for (const image of ordered) {
    if (image.name === newImageName) continue;
    if (image.moduleId !== "GENERIC_SCREENSHOT") {
      currentLegacyGroup = undefined;
      continue;
    }
    const metadata = metadataByName.get(image.name);
    let group: GenericGroupState | undefined;
    if (metadata?.genericGroupId && metadata.genericGroupHeader !== undefined) {
      const known = groups.get(metadata.genericGroupId);
      if (!known || known.header === metadata.genericGroupHeader) {
        group = known ?? {
          id: metadata.genericGroupId,
          header: metadata.genericGroupHeader,
          lastSequence: image.sequence,
        };
      }
    }
    if (!group) {
      const header = image.caption !== "" ? image.caption : latestGenericGroup?.header ?? "";
      if (currentLegacyGroup?.header === header) {
        group = currentLegacyGroup;
      } else {
        group = { id: `legacy:${image.sequence}`, header, lastSequence: image.sequence };
      }
      currentLegacyGroup = group;
    } else {
      currentLegacyGroup = undefined;
    }
    group.lastSequence = Math.max(group.lastSequence, image.sequence);
    groups.set(group.id, group);
    latestGenericGroup = group;
    image.genericGroupId = group.id;
    image.genericGroupHeader = group.header;
    if (metadata) {
      metadata.genericGroupId = group.id;
      metadata.genericGroupHeader = group.header;
    }
  }

  if (!newImageName) return;
  const image = images.find((candidate) => candidate.name === newImageName);
  const metadata = metadataByName.get(newImageName);
  if (!image || image.moduleId !== "GENERIC_SCREENSHOT" || !metadata) return;
  const candidates = [...groups.values()].filter(
    (group) => image.caption === "" || group.header === image.caption,
  );
  const group = candidates.sort((first, second) => second.lastSequence - first.lastSequence)[0] ?? {
    id: `generic:${image.sequence}`,
    header: image.caption,
    lastSequence: image.sequence,
  };
  image.genericGroupId = group.id;
  image.genericGroupHeader = group.header;
  metadata.genericGroupId = group.id;
  metadata.genericGroupHeader = group.header;
};

export const toLiteralCellFormula = (value: string): string => (value === "" ? "" : `'${value}`);

export class ExcelServiceError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "ExcelServiceError";
  }
}

const toMessage = (error: unknown): string => {
  if (error instanceof Error) return error.message;
  return String(error);
};

export const isOfficeHostAvailable = (): boolean =>
  typeof Office !== "undefined" && typeof Excel !== "undefined";

export type WorksheetActivatedHandler = (event: Excel.WorksheetActivatedEventArgs) => Promise<void>;

export const subscribeWorksheetActivated = async (
  handler: WorksheetActivatedHandler,
): Promise<() => Promise<void>> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");

  await Excel.run(async (context) => {
    context.workbook.worksheets.onActivated.add(handler);
    await context.sync();
  });

  let removed = false;
  return async () => {
    if (removed || !isOfficeHostAvailable()) return;
    removed = true;
    await Excel.run(async (context) => {
      context.workbook.worksheets.onActivated.remove(handler);
      await context.sync();
    });
  };
};

export type WorkbookPictureActivatedHandler = (
  picture: WorkbookPictureReference,
) => void | Promise<void>;

export interface WorkbookPictureSubscription {
  refresh: () => Promise<void>;
  unsubscribe: () => Promise<void>;
}

const pictureKey = (worksheetId: string, shapeId: string): string =>
  `${worksheetId}\u0000${shapeId}`;

export const subscribeWorkbookPictureActivated = async (
  handler: WorkbookPictureActivatedHandler,
): Promise<WorkbookPictureSubscription> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");

  const registered = new Set<string>();
  const pictures = new Map<string, WorkbookPictureReference>();
  let disposed = false;

  const onActivated = async (event: Excel.ShapeActivatedEventArgs): Promise<void> => {
    if (disposed) return;
    const picture = pictures.get(pictureKey(event.worksheetId, event.shapeId));
    if (picture) await handler(picture);
  };

  const refresh = async (): Promise<void> => {
    if (disposed || !isOfficeHostAvailable()) return;
    await Excel.run(async (context) => {
      const worksheets = context.workbook.worksheets;
      worksheets.load("items/id");
      await context.sync();
      for (const worksheet of worksheets.items) {
        worksheet.shapes.load("items/id,items/name,items/type");
      }
      await context.sync();
      for (const worksheet of worksheets.items) {
        for (const shape of worksheet.shapes.items) {
          if (shape.type !== "Image" || isManagedShapeName(shape.name)) continue;
          const key = pictureKey(worksheet.id, shape.id);
          pictures.set(key, {
            worksheetId: worksheet.id,
            shapeId: shape.id,
            name: shape.name,
          });
          if (registered.has(key)) continue;
          shape.onActivated.add(onActivated);
          registered.add(key);
        }
      }
      await context.sync();
    });
  };

  const unsubscribe = async (): Promise<void> => {
    if (disposed) return;
    disposed = true;
    if (!isOfficeHostAvailable()) return;
    await Excel.run(async (context) => {
      const worksheets = context.workbook.worksheets;
      worksheets.load("items/id");
      await context.sync();
      for (const worksheet of worksheets.items) worksheet.shapes.load("items/id");
      await context.sync();
      for (const worksheet of worksheets.items) {
        for (const shape of worksheet.shapes.items) {
          if (registered.has(pictureKey(worksheet.id, shape.id))) {
            shape.onActivated.remove(onActivated);
          }
        }
      }
      await context.sync();
    });
  };

  await refresh();
  return { refresh, unsubscribe };
};

export const supportsActiveShapeReading = (): boolean => {
  try {
    return Boolean(Office?.context?.requirements?.isSetSupported?.("ExcelApi", "1.19"));
  } catch {
    return false;
  }
};

/** Reads the picture currently selected in Excel (ExcelApi 1.19+). Null when none or not a plain picture. */
export const readActivePicture = async (): Promise<WorkbookPictureReference | null> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");
  return Excel.run(async (context) => {
    const shape = context.workbook.getActiveShapeOrNullObject();
    const worksheet = context.workbook.worksheets.getActiveWorksheet();
    shape.load("id,name,type");
    worksheet.load("id");
    await context.sync();
    if (shape.isNullObject || shape.type !== "Image" || isManagedShapeName(shape.name)) return null;
    return { worksheetId: worksheet.id, shapeId: shape.id, name: shape.name };
  });
};

export interface PictureSelectionWatcher {
  stop: () => Promise<void>;
}

/**
 * Watches for the tester selecting an unmanaged picture while picking is armed.
 *
 * Old behaviour only listened for "shape activated" events on pictures that existed when the
 * button was pressed, so a picture that was already selected (the normal state right after
 * Ctrl+V) or pasted afterwards was never seen. This watcher:
 *  - reports the currently selected picture immediately,
 *  - polls the active shape while armed (ExcelApi 1.19+), and
 *  - otherwise falls back to activation events, re-registering new pictures every poll.
 */
export const watchPictureSelection = async (
  handler: WorkbookPictureActivatedHandler,
  pollMs = 400,
): Promise<PictureSelectionWatcher> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");
  let stopped = false;
  let lastKey: string | undefined;
  let timer: ReturnType<typeof setTimeout> | undefined;
  let fallback: WorkbookPictureSubscription | undefined;

  const report = async (picture: WorkbookPictureReference | null) => {
    if (stopped) return;
    const key = picture ? pictureKey(picture.worksheetId, picture.shapeId) : undefined;
    if (key === lastKey) return;
    lastKey = key;
    if (picture) await handler(picture);
  };

  if (supportsActiveShapeReading()) {
    const tick = async () => {
      if (stopped) return;
      try {
        await report(await readActivePicture());
      } catch {
        // Transient host errors (e.g. while Excel is in cell edit mode) are retried next tick.
      }
      if (!stopped) timer = setTimeout(() => void tick(), pollMs);
    };
    await tick();
  } else {
    fallback = await subscribeWorkbookPictureActivated((picture) => report(picture));
    const refreshLoop = async () => {
      if (stopped || !fallback) return;
      try {
        await fallback.refresh();
      } catch {
        // Keep trying; newly pasted pictures are registered on the next pass.
      }
      if (!stopped) timer = setTimeout(() => void refreshLoop(), Math.max(pollMs, 1_500));
    };
    timer = setTimeout(() => void refreshLoop(), Math.max(pollMs, 1_500));
  }

  return {
    stop: async () => {
      stopped = true;
      if (timer !== undefined) clearTimeout(timer);
      if (fallback) await fallback.unsubscribe().catch(() => undefined);
    },
  };
};

const base64ToPngBlob = (encoded: string): Blob => {
  const marker = "base64,";
  const base64 = encoded.includes(marker) ? encoded.slice(encoded.indexOf(marker) + marker.length) : encoded;
  const binary = atob(base64);
  return new Blob([Uint8Array.from(binary, (character) => character.charCodeAt(0))], { type: "image/png" });
};

export const getWorkbookPicturePreview = async (
  picture: WorkbookPictureReference,
): Promise<PendingImage> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");
  try {
    const encoded = await Excel.run(async (context) => {
      const shape = context.workbook.worksheets
        .getItem(picture.worksheetId)
        .shapes.getItem(picture.shapeId);
      shape.load("type");
      const result = shape.getAsImage("PNG");
      await context.sync();
      if (shape.type !== "Image") throw new ExcelServiceError("Selected Excel shape is not a picture.");
      return result.value;
    });
    if (!encoded) throw new ExcelServiceError("Excel could not render the selected picture.");
    return await createPendingImage(base64ToPngBlob(encoded));
  } catch (error) {
    throw new ExcelServiceError(`Could not read selected Excel picture: ${toMessage(error)}`);
  }
};

const rangeCellHasContent = (value: unknown, formula: unknown): boolean =>
  (value !== "" && value != null) || (formula !== "" && formula != null);

export const inferExistingHeaderModule = (
  headerText: string,
  moduleIds: readonly ModuleId[],
): ModuleId => {
  const normalized = headerText.trim().toLocaleLowerCase();
  return moduleIds.find((moduleId) => {
    const module = EVIDENCE_MODULES[moduleId];
    return module.headingText.toLocaleLowerCase() === normalized ||
      module.displayName.toLocaleLowerCase() === normalized;
  }) ?? (moduleIds.includes("GENERIC_SCREENSHOT") ? "GENERIC_SCREENSHOT" : moduleIds[0]);
};

export const readSelectedExistingHeader = async (
  scenario: ScenarioContext,
): Promise<ExistingHeaderReference> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");
  return Excel.run(async (context) => {
    const activeSheet = context.workbook.worksheets.getActiveWorksheet();
    const selected = context.workbook.getSelectedRange();
    activeSheet.load("id,name");
    selected.load("address,rowIndex,columnIndex,rowCount,columnCount,text,values,formulas,top,height");
    await context.sync();
    if (activeSheet.name !== scenario.worksheetName) {
      throw new ExcelServiceError(`Select a header on ${scenario.worksheetName}.`);
    }
    const validColumn = selected.columnIndex === 0 || selected.columnIndex === 5;
    const validWidth = selected.columnCount === 1 || selected.columnCount === 4;
    if (!validColumn || !validWidth || selected.rowCount !== 1) {
      throw new ExcelServiceError("Select one header cell or one header row in A:D or F:I.");
    }
    const populated = selected.text[0]
      .map((text, index) => ({ text: text.trim(), index }))
      .filter(({ text, index }) => text !== "" || rangeCellHasContent(selected.values[0]?.[index], selected.formulas[0]?.[index]));
    if (populated.length !== 1 || populated[0].text === "") {
      throw new ExcelServiceError("The selected header must contain exactly one visible text value.");
    }
    if (populated[0].index !== 0) {
      throw new ExcelServiceError("The selected header text must start in column A or F.");
    }
    if (populated[0].text.length > CAPTION_MAXIMUM_LENGTH) {
      throw new ExcelServiceError(`Header exceeds ${CAPTION_MAXIMUM_LENGTH} characters.`);
    }
    return {
      worksheetId: activeSheet.id,
      worksheetName: activeSheet.name,
      address: selected.address,
      rowIndex: selected.rowIndex,
      columnIndex: selected.columnIndex as 0 | 5,
      columnCount: selected.columnCount as 1 | 4,
      text: populated[0].text,
      top: selected.top,
      height: selected.height,
    };
  }).catch((error: unknown) => {
    throw new ExcelServiceError(toMessage(error));
  });
};

export const scanExistingEvidence = async (
  header: ExistingHeaderReference,
  moduleId: ModuleId,
): Promise<ExistingEvidenceScan> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");
  const module = EVIDENCE_MODULES[moduleId];
  const expectedColumn = module.placement === "right" ? 5 : 0;
  if (header.columnIndex !== expectedColumn) {
    throw new ExcelServiceError(
      `${module.displayName} headers must be selected from ${expectedColumn === 5 ? "F:I" : "A:D"}.`,
    );
  }
  return Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getItem(header.worksheetId);
    const shapes = sheet.shapes;
    const usedRange = sheet.getUsedRangeOrNullObject(true);
    const slot = sheet.getRange(
      moduleId === "GENERIC_SCREENSHOT"
        ? "A1:I1"
        : module.placement === "right"
          ? LAYOUT_CONFIG.rightAnchorRange
          : LAYOUT_CONFIG.leftAnchorRange,
    );
    const rightSlot = sheet.getRange(LAYOUT_CONFIG.rightAnchorRange);
    const source = sheet.getRangeByIndexes(header.rowIndex, header.columnIndex, 1, header.columnCount);
    shapes.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height,items/altTextDescription");
    usedRange.load("rowIndex,rowCount");
    slot.load("left,width");
    rightSlot.load("left");
    source.load("text");
    await context.sync();
    const sourceText = source.text[0]?.map((value) => value.trim()).find(Boolean) ?? "";
    if (sourceText !== header.text) throw new ExcelServiceError("The selected header changed. Select it again.");

    let boundaryTop = Number.POSITIVE_INFINITY;
    if (!usedRange.isNullObject) {
      const firstRow = header.rowIndex + 1;
      const finalRow = usedRange.rowIndex + usedRange.rowCount;
      if (firstRow < finalRow) {
        const anchors = sheet.getRangeByIndexes(firstRow, 0, finalRow - firstRow, 9);
        anchors.load("values,formulas");
        await context.sync();
        const boundaryOffset = anchors.values.findIndex((row, offset) =>
          [0, 1, 2, 3, 5, 6, 7, 8].some((columnIndex) =>
            rangeCellHasContent(row[columnIndex], anchors.formulas[offset]?.[columnIndex])),
        );
        if (boundaryOffset >= 0) {
          const boundary = sheet.getRangeByIndexes(firstRow + boundaryOffset, 0, 1, 1);
          boundary.load("top");
          await context.sync();
          boundaryTop = boundary.top;
        }
      }
    }
    const slotLeft = slot.left;
    const slotRight = slot.left + slot.width;
    const pictures: ExistingEvidencePictureCandidate[] = shapes.items
      .filter((shape) => {
        if (shape.type !== "Image" || isManagedShapeName(shape.name)) return false;
        const center = shape.left + shape.width / 2;
        return shape.top >= header.top + header.height && shape.top < boundaryTop && center >= slotLeft && center <= slotRight;
      })
      .sort((first, second) => first.top - second.top || first.left - second.left)
      .map((shape) => ({
        worksheetId: header.worksheetId,
        shapeId: shape.id,
        name: shape.name,
        left: shape.left,
        top: shape.top,
        width: shape.width,
        height: shape.height,
        side: shape.left + shape.width / 2 >= rightSlot.left ? "right" : "left",
      }));
    // Pictures the add-in already manages under this header are not offered for conversion,
    // but the tester should see that the header is already linked instead of "nothing found".
    const headerAddress = rowAddress(header.rowIndex, header.columnIndex);
    const managedCount = shapes.items.filter((shape) => {
      const parsed = parseImageShapeName(shape.name);
      if (!parsed) return false;
      const metadata = parseManagedMetadata(shape.altTextDescription ?? "", parsed.moduleId);
      if (metadata.heading?.address === headerAddress) return true;
      const center = shape.left + shape.width / 2;
      return shape.top >= header.top + header.height && shape.top < boundaryTop && center >= slotLeft && center <= slotRight;
    }).length;
    return { header, pictures, managedCount };
  }).catch((error: unknown) => {
    throw new ExcelServiceError(toMessage(error));
  });
};

export interface ConvertExistingEvidenceInput {
  scenario: ScenarioContext;
  testTypeId: TestTypeId;
  moduleId: ModuleId;
  header?: ExistingHeaderReference;
  pictures: readonly ExistingEvidencePictureCandidate[];
}

export const readExistingPictureCandidate = async (
  scenario: ScenarioContext,
  picture: WorkbookPictureReference,
): Promise<ExistingEvidencePictureCandidate> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");
  return Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getItem(picture.worksheetId);
    const shape = sheet.shapes.getItem(picture.shapeId);
    const rightSlot = sheet.getRange(LAYOUT_CONFIG.rightAnchorRange);
    sheet.load("name");
    shape.load("id,name,type,left,top,width,height");
    rightSlot.load("left");
    await context.sync();
    if (sheet.name !== scenario.worksheetName) {
      throw new ExcelServiceError(`Select a picture on ${scenario.worksheetName}.`);
    }
    if (shape.type !== "Image" || isManagedShapeName(shape.name)) {
      throw new ExcelServiceError("Select an unmanaged Excel picture.");
    }
    return {
      worksheetId: picture.worksheetId,
      shapeId: shape.id,
      name: shape.name,
      left: shape.left,
      top: shape.top,
      width: shape.width,
      height: shape.height,
      side: (shape.left + shape.width / 2 >= rightSlot.left ? "right" : "left") as GenericSide,
    };
  }).catch((error: unknown) => {
    throw new ExcelServiceError(toMessage(error));
  });
};

export const convertExistingEvidence = async ({
  scenario,
  testTypeId,
  moduleId,
  header,
  pictures,
}: ConvertExistingEvidenceInput): Promise<ExistingEvidenceConversionResult> => {
  if (pictures.length === 0) throw new ExcelServiceError("Select at least one picture to convert.");
  if (!isTestTypeId(testTypeId) || !TEST_TYPE_PROFILES[testTypeId].moduleIds.includes(moduleId)) {
    throw new ExcelServiceError("Evidence type is unavailable for selected test type.");
  }
  const headerless = !header;
  if (headerless && EVIDENCE_MODULES[moduleId].showHeading) {
    throw new ExcelServiceError("This evidence type requires a worksheet header.");
  }
  const expectedColumn = EVIDENCE_MODULES[moduleId].placement === "right" ? 5 : 0;
  if (header && (header.worksheetName !== scenario.worksheetName || header.columnIndex !== expectedColumn)) {
    throw new ExcelServiceError("The selected existing header no longer matches this evidence type.");
  }
  const orderedPictures = [...pictures].sort(
    (first, second) => first.top - second.top || first.left - second.left || first.shapeId.localeCompare(second.shapeId),
  );

  return Excel.run(async (context) => {
    const worksheetId = header?.worksheetId ?? orderedPictures[0].worksheetId;
    const sheet = context.workbook.worksheets.getItem(worksheetId);
    const shapes = sheet.shapes;
    const sourceHeader = header
      ? sheet.getRangeByIndexes(header.rowIndex, header.columnIndex, 1, header.columnCount)
      : undefined;
    const { store: groupOrderStore, order: previousGroupOrder } = await loadSheetGroupOrder(context, scenario);
    const journalSetting = context.workbook.settings.getItemOrNullObject(CONVERSION_JOURNAL_KEY);
    shapes.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height,items/altTextDescription");
    sourceHeader?.load("text,values,formulas");
    journalSetting.load("value");
    await context.sync();

    const currentHeaderText = sourceHeader?.text[0]?.map((value) => value.trim()).find(Boolean) ?? "";
    if (header && currentHeaderText !== header.text) {
      throw new ExcelServiceError("The selected header changed. Read it again before converting.");
    }
    const targetScenarioKey = scenarioKey(scenario.scenarioId);
    const shapeById = new Map(shapes.items.map((shape) => [shape.id, shape]));
    let storedJournal = journalSetting.isNullObject ? undefined : parseConversionJournal(journalSetting.value);
    if (storedJournal?.items.every((item) => {
      const shape = shapeById.get(item.shapeId);
      if (!shape || shape.name !== item.targetName) return false;
      const parsed = parseImageShapeName(shape.name);
      return parsed && parseManagedMetadata(shape.altTextDescription ?? "", parsed.moduleId).conversionId ===
        storedJournal?.conversionId;
    })) {
      context.workbook.settings.add(CONVERSION_JOURNAL_KEY, null);
      await context.sync();
      storedJournal = undefined;
    }
    const matchingJournal = storedJournal &&
      storedJournal.worksheetId === worksheetId &&
      storedJournal.worksheetName === scenario.worksheetName &&
      storedJournal.scenarioId === scenario.scenarioId &&
      storedJournal.testTypeId === testTypeId &&
      storedJournal.moduleId === moduleId &&
      Boolean(storedJournal.headerless) === headerless &&
      (headerless || (
        storedJournal.headerRowIndex === header!.rowIndex &&
        storedJournal.headerColumnIndex === header!.columnIndex &&
        storedJournal.headerText === header!.text
      ))
        ? storedJournal
        : undefined;
    if (storedJournal && !matchingJournal) {
      throw new ExcelServiceError(
        "Another evidence conversion was interrupted. Return to its worksheet and header to finish it.",
      );
    }

    type ConversionPlan = {
      picture: ExistingEvidencePictureCandidate;
      shape: Excel.Shape;
      sequence: number;
      name: string;
    };
    let conversionId: string;
    let plans: ConversionPlan[];
    if (matchingJournal) {
      conversionId = matchingJournal.conversionId;
      plans = matchingJournal.items.map((item) => {
        const shape = shapeById.get(item.shapeId);
        if (
          !shape ||
          shape.type !== "Image" ||
          (shape.name !== item.sourceName && shape.name !== item.targetName)
        ) throw new ExcelServiceError(`Interrupted picture "${item.sourceName}" changed and cannot be recovered safely.`);
        const geometryMatches = [
          [shape.left, item.left],
          [shape.top, item.top],
          [shape.width, item.width],
          [shape.height, item.height],
        ].every(([current, prepared]) => Math.abs(current - prepared) < 0.5);
        if (!geometryMatches) {
          throw new ExcelServiceError(`Interrupted picture "${item.sourceName}" moved or resized.`);
        }
        return {
          picture: {
            worksheetId,
            shapeId: item.shapeId,
            name: item.sourceName,
            side: item.side,
            left: item.left,
            top: item.top,
            width: item.width,
            height: item.height,
          },
          shape,
          sequence: item.sequence,
          name: item.targetName,
        };
      });
    } else {
      const selected = orderedPictures.map((picture) => {
        if (picture.worksheetId !== worksheetId) {
          throw new ExcelServiceError(`Picture "${picture.name}" is on another worksheet.`);
        }
        const shape = shapeById.get(picture.shapeId);
        if (!shape || shape.type !== "Image" || isManagedShapeName(shape.name)) {
          throw new ExcelServiceError(`Picture "${picture.name}" changed. Read the header again.`);
        }
        const geometryMatches = [
          [shape.left, picture.left],
          [shape.top, picture.top],
          [shape.width, picture.width],
          [shape.height, picture.height],
        ].every(([current, scanned]) => Math.abs(current - scanned) < 0.5);
        if (!geometryMatches) {
          throw new ExcelServiceError(`Picture "${picture.name}" moved or resized. Read the header again.`);
        }
        return { picture, shape };
      });
      const reservedNames = shapes.items.map((shape) => shape.name);
      const headerSequenceFloor = Math.max(
        0,
        ...headerSequencesForScenario(await loadHeaderOnlyStore(context), scenario.worksheetName, scenario.scenarioId),
      ) + 1;
      plans = selected.map(({ picture, shape }) => {
        const sequence = Math.max(nextEvidenceSequence(reservedNames, targetScenarioKey), headerSequenceFloor);
        const name = imageShapeName(scenario.scenarioId, moduleId, sequence);
        if (reservedNames.includes(name)) throw new ExcelServiceError(`Managed picture name "${name}" already exists.`);
        reservedNames.push(name);
        return { picture, shape, sequence, name };
      });
      conversionId = `conversion:${Date.now().toString(36)}:${plans[0].sequence}`;
      context.workbook.settings.add(CONVERSION_JOURNAL_KEY, {
        version: 1,
        conversionId,
        worksheetId,
        worksheetName: scenario.worksheetName,
        scenarioId: scenario.scenarioId,
        testTypeId,
        moduleId,
        headerRowIndex: header?.rowIndex ?? -1,
        headerColumnIndex: header?.columnIndex ?? 0,
        headerText: header?.text ?? "",
        headerless,
        items: plans.map(({ picture, sequence, name }) => ({
          shapeId: picture.shapeId,
          sourceName: picture.name,
          targetName: name,
          sequence,
          side: picture.side,
          left: picture.left,
          top: picture.top,
          width: picture.width,
          height: picture.height,
        })),
      } satisfies ConversionJournal);
      await context.sync();
    }
    const genericGroupId = moduleId === "GENERIC_SCREENSHOT" ? `generic:${plans[0].sequence}` : undefined;
    const heading: ManagedHeadingMetadata | undefined = header
      ? (() => {
          const anchorAddress = rowAddress(header.rowIndex, header.columnIndex);
          const finalColumn = header.columnIndex + header.columnCount - 1;
          const finalColumnName = String.fromCharCode(65 + finalColumn);
          return {
            address: anchorAddress,
            rangeAddress: `${anchorAddress}:${finalColumnName}${header.rowIndex + 1}`,
            text: header.text,
            origin: "adopted",
            columnCount: header.columnCount,
            formula: typeof sourceHeader?.formulas[0]?.[0] === "string" && sourceHeader.formulas[0][0] !== ""
              ? sourceHeader.formulas[0][0]
              : undefined,
          };
        })()
      : undefined;
    const unitId = heading ? `heading:${worksheetId}:${heading.rangeAddress}` : conversionId;

    const convertedMetadataByShapeId = new Map<string, ManagedShapeMetadata>();
    for (const { picture, shape, name } of plans) {
      const metadata: ManagedShapeMetadata = {
        version: MANAGED_METADATA_VERSION,
        testTypeId,
        caption: moduleId === "GENERIC_SCREENSHOT" ? header?.text ?? "" : "",
        side: moduleId === "GENERIC_SCREENSHOT" ? picture.side : undefined,
        genericGroupId,
        genericGroupHeader: moduleId === "GENERIC_SCREENSHOT" ? header?.text ?? "" : undefined,
        heading,
        conversionId,
        sourceShapeId: picture.shapeId,
        conversionKind: headerless ? "headerless" : "headed",
        unitId,
      };
      shape.name = name;
      shape.altTextTitle = EVIDENCE_MODULES[moduleId].displayName;
      shape.altTextDescription = JSON.stringify(metadata);
      convertedMetadataByShapeId.set(shape.id, metadata);
    }
    if (header) {
      const headerAnchor = sheet.getRangeByIndexes(header.rowIndex, header.columnIndex, 1, 1);
      formatHeadingCell(headerAnchor, await loadHeadingStyle(context));
    }

    const targetNameByShapeId = new Map(plans.map(({ picture, name }) => [picture.shapeId, name]));
    const managed = shapes.items.flatMap((shape) => {
      const effectiveName = targetNameByShapeId.get(shape.id) ?? shape.name;
      const parsed = parseImageShapeName(effectiveName);
      if (parsed?.scenarioKey !== targetScenarioKey) return [];
      const metadata = convertedMetadataByShapeId.get(shape.id) ??
        parseManagedMetadata(shape.altTextDescription ?? "", parsed.moduleId);
      return [{ shape, name: effectiveName, parsed, metadata }];
    });
    const layoutImages: LayoutImage[] = managed.map(({ shape, name, parsed, metadata }) => ({
      name,
      moduleId: parsed.moduleId,
      sequence: parsed.sequence,
      naturalWidth: shape.width,
      naturalHeight: shape.height,
      caption: metadata.caption,
      side: metadata.side,
      genericGroupId: metadata.genericGroupId,
      genericGroupHeader: metadata.genericGroupHeader,
    }));
    const metadataByName = new Map(managed.map(({ name, metadata }) => [name, metadata]));
    resolveGenericGroups(layoutImages, metadataByName);
    const groups = getEvidenceLayoutGroups(
      [...new Set(layoutImages.map((image) => image.moduleId))],
      layoutImages,
      previousGroupOrder,
    );
    const actualTop = new Map(managed.map(({ shape, name }) => [name, shape.top]));
    const physicalOrder = [...groups]
      .sort((first, second) => {
        const firstTop = Math.min(...first.rows.flat().map((image) => actualTop.get(image.name) ?? Number.POSITIVE_INFINITY));
        const secondTop = Math.min(...second.rows.flat().map((image) => actualTop.get(image.name) ?? Number.POSITIVE_INFINITY));
        return firstTop - secondTop;
      })
      .map((group) => group.key);
    const groupOrderChanged = physicalOrder.some((key, index) => previousGroupOrder[index] !== key) ||
      physicalOrder.length !== previousGroupOrder.length;
    saveSheetGroupOrder(context, groupOrderStore, scenario, physicalOrder);
    context.workbook.settings.add(CONVERSION_JOURNAL_KEY, null);
    await context.sync();

    return {
      conversionId,
      converted: plans.map(({ picture, name }) => ({ shapeId: picture.shapeId, name })),
      preservedInPlace: plans.length,
      groupOrderChanged,
    };
  }).catch((error: unknown) => {
    throw new ExcelServiceError(toMessage(error));
  });
};

export const readCurrentScenario = async (): Promise<ScenarioReadResult> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Open this page inside an Excel task pane.");

  return Excel.run(async (context) => {
    const activeSheet = context.workbook.worksheets.getActiveWorksheet();
    activeSheet.load("name");
    await context.sync();

    let targetSheet = activeSheet;
    if (isSummaryWorksheet(activeSheet.name)) {
      const selectedRange = context.workbook.getSelectedRange();
      const summaryProbe = activeSheet.getRange("A1:P10");
      selectedRange.load("rowIndex");
      summaryProbe.load("text");
      await context.sync();

      const scenarioColumn = findSummaryScenarioColumn(summaryProbe.text);
      if (!scenarioColumn) return { kind: "notLoaded", reason: "summary-header-not-found" };
      if (selectedRange.rowIndex === scenarioColumn.headerRowIndex) {
        return { kind: "notLoaded", reason: "summary-row-empty" };
      }

      const summaryRow = activeSheet.getRangeByIndexes(selectedRange.rowIndex, 0, 1, 16);
      summaryRow.load("text");
      await context.sync();
      const targetName = summaryRow.text[0]?.[scenarioColumn.columnIndex]?.trim() ?? "";
      if (!targetName) return { kind: "notLoaded", reason: "summary-row-empty" };

      targetSheet = context.workbook.worksheets.getItemOrNullObject(targetName);
      targetSheet.load("name");
      await context.sync();
      if (targetSheet.isNullObject) {
        return { kind: "notLoaded", reason: "summary-target-missing" };
      }
    }

    const scenarioProbe = targetSheet.getRange("A1:P12");
    scenarioProbe.load("text");
    await context.sync();

    const discovery = discoverScenario(scenarioProbe.text, targetSheet.name);
    if (discovery.scenario) return { kind: "loaded", scenario: discovery.scenario };
    return {
      kind: "notLoaded",
      reason: discovery.headerFound ? "scenario-data-not-found" : "utility-sheet",
    };
  });
};

export const updateScenarioStatus = async (
  scenario: ScenarioContext,
  status: Exclude<EvidenceStatus, "UNCHANGED">,
): Promise<string> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");
  if (!scenario.statusCellAddress || !DISCOVERED_STATUS_ADDRESS.test(scenario.statusCellAddress)) {
    throw new ExcelServiceError("Status column could not be located for this test scenario.");
  }

  return Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getItem(scenario.worksheetName);
    const statusCell = sheet.getRange(scenario.statusCellAddress!);
    const tabColor = STATUS_TAB_COLORS[status];

    statusCell.values = [[status]];
    sheet.tabColor = tabColor;
    await context.sync();
    return tabColor;
  });
};

export interface InsertEvidenceInput {
  scenario: ScenarioContext;
  testTypeId: TestTypeId;
  moduleId: ModuleId;
  image: PendingImage;
  caption: string;
  side?: GenericSide;
  sourceShape?: WorkbookPictureReference;
  adoptedHeader?: ExistingHeaderReference;
}

const rowAddress = (rowIndex: number, columnIndex: number): string =>
  `${columnIndex === 5 ? "F" : "A"}${rowIndex + 1}`;

const parseCellAddress = (address: string): { rowIndex: number; columnIndex: number } | undefined => {
  const match = /^([A-Z])(\d+)/.exec(address);
  if (!match) return undefined;
  return { rowIndex: Number(match[2]) - 1, columnIndex: match[1].charCodeAt(0) - 65 };
};

const anchorsFromRanges = (
  leftRange: Excel.Range,
  rightRange: Excel.Range,
  fullRange: Excel.Range,
): LayoutAnchors => ({
  left: { left: leftRange.left, top: 0, width: leftRange.width, height: 0 },
  // Right images start at column F but match the A:D width so both sides stay uniform.
  right: { left: rightRange.left, top: 0, width: leftRange.width, height: 0 },
  full: { left: fullRange.left, top: 0, width: fullRange.width, height: 0 },
});

const ROW_CHUNK = 1_000;
const CELL_SCAN_CHUNK = 500;

/** Loads real row heights (wrapped text, custom heights, hidden rows) in bulk. */
class WorksheetRowMetrics {
  private heights: number[] = [];

  constructor(
    private readonly context: Excel.RequestContext,
    private readonly sheet: Excel.Worksheet,
  ) {}

  get grid(): ArrayRowGrid {
    return new ArrayRowGrid(this.heights);
  }

  get loaded(): number {
    return this.heights.length;
  }

  get bottom(): number {
    return this.heights.reduce((sum, height) => sum + height, 0);
  }

  async ensureRows(throughRow: number): Promise<void> {
    const target = Math.min(MAX_ROW_INDEX + 1, throughRow + 1);
    while (this.heights.length < target) {
      const start = this.heights.length;
      const count = Math.min(ROW_CHUNK, MAX_ROW_INDEX + 1 - start);
      const range = this.sheet.getRangeByIndexes(start, 0, count, 1);
      const properties = range.getRowProperties({ rowHidden: true, format: { rowHeight: true } });
      await this.context.sync();
      const rows = properties.value ?? [];
      for (let offset = 0; offset < count; offset += 1) {
        const row = rows[offset];
        const height = row?.rowHidden ? 0 : Number(row?.format?.rowHeight ?? 15);
        this.heights.push(Number.isFinite(height) && height >= 0 ? height : 15);
      }
    }
  }

  async ensureTop(top: number): Promise<void> {
    while (this.bottom <= top && this.heights.length <= MAX_ROW_INDEX) {
      await this.ensureRows(this.heights.length + ROW_CHUNK - 1);
    }
  }
}

interface OldHeading {
  record: ManagedHeadingMetadata;
  /** Where the heading currently is (may differ from record.address after row inserts). */
  address: string;
  rowIndex: number;
  columnIndex: number;
  status: "owned" | "edited";
  /** Formula to write when the heading moves (preserves user edits). */
  formula: string;
  displayText: string;
  clearRange: string;
  /** Color the header currently has; it travels with the header when it moves. */
  fill: string;
}

interface ScopeItem {
  shape: Excel.Shape;
  moduleId: ModuleId;
  sequence: number;
  metadata: ManagedShapeMetadata;
}

interface ReflowRequest {
  scenario: ScenarioContext;
  testTypeId: TestTypeId;
  insert?: {
    moduleId: ModuleId;
    caption: string;
    side: GenericSide;
    image: PendingImage;
    sourceShape?: WorkbookPictureReference;
  };
  insertHeader?: { text: string };
  removeLatest?: boolean;
  /** undefined: keep stored order; null: reset to chronological; array: apply. */
  requestedOrder?: readonly string[] | null;
  adoptedHeader?: ExistingHeaderReference;
  journal?: boolean;
}

interface ReflowResult {
  name: string;
  groups: EvidenceGroupDescriptor[];
  hasManualOrder: boolean;
}

const cellHasContent = (cell: Excel.Range): boolean => {
  const value = cell.values[0]?.[0];
  const formula = cell.formulas[0]?.[0];
  return (value !== "" && value != null) || (formula !== "" && formula != null);
};

const headingFingerprintMatches = (fill: unknown, candidates: readonly (string | undefined)[]): boolean =>
  typeof fill === "string" &&
  candidates.some((candidate) => candidate !== undefined && candidate.toUpperCase() === fill.toUpperCase());

/** Excel reports a cell with no fill as white; keep "No Fill" headers fill-less when they move. */
const currentHeadingFill = (cellFill: unknown, stored: string | undefined, fallback: string): string => {
  const normalized = normalizeHeadingFill(cellFill);
  if (!normalized) return stored ?? fallback;
  if (normalized === "#FFFFFF" && stored !== "#FFFFFF") return NO_FILL;
  return normalized;
};

const runReflow = async (
  context: Excel.RequestContext,
  request: ReflowRequest,
): Promise<ReflowResult & { createdName?: string }> => {
  const { scenario, testTypeId } = request;
  const sheet = context.workbook.worksheets.getItem(scenario.worksheetName);
  const shapes = sheet.shapes;
  const leftRange = sheet.getRange(LAYOUT_CONFIG.leftAnchorRange);
  const rightRange = sheet.getRange(LAYOUT_CONFIG.rightAnchorRange);
  const fullRange = sheet.getRange(LAYOUT_CONFIG.fullAnchorRange);
  const usedRange = sheet.getRange("A:I").getUsedRangeOrNullObject(true);
  // General and SOA share one layout per sheet; testTypeId only tags newly created items.
  const scope = arrangementScope(scenario, testTypeId);
  const { store: groupOrderStore, order: storedOrder } = await loadSheetGroupOrder(context, scenario);
  const headerStore = await loadHeaderOnlyStore(context);
  const headingStyle = await loadHeadingStyle(context);
  const sourcePicture = request.insert?.sourceShape
    ? context.workbook.worksheets
        .getItem(request.insert.sourceShape.worksheetId)
        .shapes.getItem(request.insert.sourceShape.shapeId)
    : undefined;
  const adoptedHeaderRange = request.adoptedHeader
    ? sheet.getRangeByIndexes(
        request.adoptedHeader.rowIndex,
        request.adoptedHeader.columnIndex,
        1,
        request.adoptedHeader.columnCount,
      )
    : undefined;
  shapes.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height,items/altTextDescription");
  leftRange.load("left,width");
  rightRange.load("left,width");
  fullRange.load("left,width");
  usedRange.load("rowIndex,rowCount");
  sourcePicture?.load("type,width,height");
  adoptedHeaderRange?.load("text,values,formulas");
  await context.sync();

  if (sourcePicture && sourcePicture.type !== "Image") {
    throw new ExcelServiceError("Selected Excel shape is not a picture.");
  }
  const adoptedHeader = request.adoptedHeader;
  if (adoptedHeader && request.insert) {
    const expectedColumn = EVIDENCE_MODULES[request.insert.moduleId].placement === "right" ? 5 : 0;
    const currentText = adoptedHeaderRange?.text.flat().map((value) => value.trim()).find(Boolean) ?? "";
    if (
      adoptedHeader.worksheetName !== scenario.worksheetName ||
      adoptedHeader.columnIndex !== expectedColumn ||
      currentText !== adoptedHeader.text
    ) {
      throw new ExcelServiceError("The selected existing header changed or no longer matches this evidence type.");
    }
  }

  const anchors = anchorsFromRanges(leftRange, rightRange, fullRange);
  const targetScenarioKey = scenarioKey(scenario.scenarioId);
  const scopeItems: ScopeItem[] = [];
  for (const shape of shapes.items) {
    const parsed = parseImageShapeName(shape.name);
    if (parsed?.scenarioKey !== targetScenarioKey) continue;
    const metadata = parseManagedMetadata(shape.altTextDescription ?? "", parsed.moduleId);
    scopeItems.push({ shape, moduleId: parsed.moduleId, sequence: parsed.sequence, metadata });
  }
  let headerEntries = headerEntriesFor(headerStore, scope);
  if (request.journal && scopeItems.length === 0 && headerEntries.length === 0) {
    throw new ExcelServiceError("No evidence exists to arrange.");
  }

  // ----- Operation -----
  let removedItem: ScopeItem | undefined;
  let removedHeader: HeaderOnlyEntry | undefined;
  let resultName = "";
  if (request.removeLatest) {
    const latestImage = [...scopeItems].sort((first, second) => second.sequence - first.sequence)[0];
    const latestHeader = [...headerEntries].sort((first, second) => second.sequence - first.sequence)[0];
    if (!latestImage && !latestHeader) {
      throw new ExcelServiceError("No add-in-created evidence exists for this scenario.");
    }
    if (latestHeader && (!latestImage || latestHeader.sequence > latestImage.sequence)) {
      removedHeader = latestHeader;
      resultName = `header "${latestHeader.text}"`;
    } else {
      removedItem = latestImage;
      resultName = latestImage.shape.name;
    }
  }

  const usedSequences = [
    ...shapes.items.flatMap((shape) => {
      const parsed = parseImageShapeName(shape.name);
      return parsed?.scenarioKey === targetScenarioKey ? [parsed.sequence] : [];
    }),
    ...headerSequencesForScenario(headerStore, scenario.worksheetName, scenario.scenarioId),
  ];
  const nextSequence = Math.max(0, ...usedSequences) + 1;

  const layoutImages: LayoutImage[] = [];
  const metadataByName = new Map<string, ManagedShapeMetadata>();
  for (const item of scopeItems) {
    if (item === removedItem) continue;
    metadataByName.set(item.shape.name, item.metadata);
    layoutImages.push({
      name: item.shape.name,
      moduleId: item.moduleId,
      sequence: item.sequence,
      naturalWidth: item.shape.width,
      naturalHeight: item.shape.height,
      caption: item.metadata.caption,
      side: item.metadata.side,
      genericGroupId: item.metadata.genericGroupId,
      genericGroupHeader: item.metadata.genericGroupHeader,
      preserveSize: Boolean(item.metadata.conversionId),
    });
  }
  if (removedHeader) headerEntries = headerEntries.filter((entry) => entry !== removedHeader);
  if (request.insertHeader) {
    const text = request.insertHeader.text;
    const existingGroup = [...metadataByName.values()].some(
      (metadata) => metadata.genericGroupHeader === text,
    ) || headerEntries.some((entry) => entry.text === text) ||
      layoutImages.some((image) => image.moduleId === "GENERIC_SCREENSHOT" && image.caption === text);
    if (existingGroup) {
      throw new ExcelServiceError(`Header "${text}" already exists on this sheet. New screenshots with this Header join it.`);
    }
    headerEntries = [...headerEntries, { ...scope, sequence: nextSequence, text }];
    resultName = `header "${text}"`;
  }
  const headerNameToEntry = new Map<string, HeaderOnlyEntry>();
  for (const entry of headerEntries) {
    const name = headerOnlyName(entry.sequence);
    headerNameToEntry.set(name, entry);
    metadataByName.set(name, {
      version: MANAGED_METADATA_VERSION,
      testTypeId: entry.testTypeId,
      caption: entry.text,
      side: "left",
      genericGroupId: headerOnlyGroupId(entry.sequence),
      genericGroupHeader: entry.text,
      heading: entry.address ? { address: entry.address, text: entry.text, origin: "generated" } : undefined,
    });
    layoutImages.push({
      name,
      moduleId: "GENERIC_SCREENSHOT",
      sequence: entry.sequence,
      naturalWidth: 1,
      naturalHeight: 1,
      caption: entry.text,
      side: "left",
      genericGroupId: headerOnlyGroupId(entry.sequence),
      genericGroupHeader: entry.text,
      headerOnly: true,
    });
  }

  let createdName: string | undefined;
  if (request.insert) {
    const { moduleId, caption, side, image } = request.insert;
    createdName = imageShapeName(scenario.scenarioId, moduleId, nextSequence);
    resultName = createdName;
    layoutImages.push({
      name: createdName,
      moduleId,
      sequence: nextSequence,
      naturalWidth: sourcePicture?.width ?? image.width * 0.75,
      naturalHeight: sourcePicture?.height ?? image.height * 0.75,
      caption,
      side,
    });
    metadataByName.set(createdName, {
      version: MANAGED_METADATA_VERSION,
      testTypeId,
      caption,
      side: moduleId === "GENERIC_SCREENSHOT" ? side : undefined,
    });
  }
  resolveGenericGroups(layoutImages, metadataByName, createdName);

  const selectedModules = [...new Set(layoutImages.map((image) => image.moduleId))];
  let groupOrder: string[] = request.requestedOrder === null
    ? []
    : request.requestedOrder
      ? [...request.requestedOrder]
      : storedOrder;
  const groups = () => getEvidenceLayoutGroups(selectedModules, layoutImages, groupOrder);
  const groupKeyByName = new Map<string, string>();
  for (const group of groups()) {
    for (const image of [...group.rows.flat(), ...group.headerOnlyItems]) groupKeyByName.set(image.name, group.key);
  }

  // ----- Row metrics -----
  const metrics = new WorksheetRowMetrics(context, sheet);
  const allBottoms = shapes.items.map((shape) => shape.top + shape.height);
  const usedLastRow = usedRange.isNullObject ? 0 : usedRange.rowIndex + usedRange.rowCount;
  await metrics.ensureRows(Math.max(usedLastRow, adoptedHeader?.rowIndex ?? 0) + 200);
  await metrics.ensureTop(Math.max(0, ...allBottoms) + 1);

  // ----- Old headings and ownership -----
  const oldRecords: Array<{ record: ManagedHeadingMetadata; ownerNames: string[]; moduleId: ModuleId }> = [];
  const recordByAddress = new Map<string, (typeof oldRecords)[number]>();
  const addRecord = (record: ManagedHeadingMetadata | undefined, ownerName: string, moduleId: ModuleId) => {
    if (!record) return;
    const existing = recordByAddress.get(record.address);
    if (existing) {
      existing.ownerNames.push(ownerName);
      return;
    }
    const entry = { record, ownerNames: [ownerName], moduleId };
    recordByAddress.set(record.address, entry);
    oldRecords.push(entry);
  };
  for (const item of scopeItems) addRecord(item.metadata.heading, item.shape.name, item.moduleId);
  for (const entry of headerEntriesFor(headerStore, scope)) {
    if (entry.address) addRecord({ address: entry.address, text: entry.text, origin: "generated" }, headerOnlyName(entry.sequence), "GENERIC_SCREENSHOT");
  }
  if (adoptedHeader && createdName) {
    addRecord({
      address: rowAddress(adoptedHeader.rowIndex, adoptedHeader.columnIndex),
      text: adoptedHeader.text,
      origin: "adopted",
      columnCount: adoptedHeader.columnCount,
      rangeAddress: `${rowAddress(adoptedHeader.rowIndex, adoptedHeader.columnIndex)}:${String.fromCharCode(65 + adoptedHeader.columnIndex + adoptedHeader.columnCount - 1)}${adoptedHeader.rowIndex + 1}`,
    }, createdName, request.insert!.moduleId);
  }

  const shapeByName = new Map(shapes.items.map((shape) => [shape.name, shape]));
  const grid0 = metrics.grid;
  // Older add-in versions wrote headings without recording their address. Recognize such a
  // heading when it sits directly above its group's first picture with the expected text.
  const legacyHeadingProbes: Array<{ name: string; moduleId: ModuleId; text: string; rowIndex: number }> = [];
  for (const item of scopeItems) {
    if (item.metadata.heading || item === removedItem || !hasManagedHeading(item.moduleId, item.metadata)) continue;
    const text = item.moduleId === "GENERIC_SCREENSHOT"
      ? item.metadata.genericGroupHeader ?? item.metadata.caption
      : EVIDENCE_MODULES[item.moduleId].headingText;
    if (!text) continue;
    try {
      const rowIndex = grid0.rowAt(item.shape.top) - 1;
      if (rowIndex >= 0) legacyHeadingProbes.push({ name: item.shape.name, moduleId: item.moduleId, text, rowIndex });
    } catch {
      // Grid covers every shape; skip defensively.
    }
  }
  for (const probe of legacyHeadingProbes) {
    const columnIndex = probe.moduleId !== "GENERIC_SCREENSHOT" && EVIDENCE_MODULES[probe.moduleId].placement === "right" ? 5 : 0;
    addRecord({ address: rowAddress(probe.rowIndex, columnIndex), text: probe.text, origin: "generated" }, probe.name, probe.moduleId);
  }
  const probeCells = oldRecords.map(({ record, ownerNames }) => {
    const parsedAddress = parseCellAddress(record.address);
    const columnIndex = parsedAddress?.columnIndex === 5 ? 5 : 0;
    const candidates: number[] = [];
    if (parsedAddress) candidates.push(parsedAddress.rowIndex);
    // Rows inserted above evidence move pictures and cells together; look directly above the
    // owner picture too so a shifted heading is still recognized as ours.
    const ownerTops = ownerNames.flatMap((name) => {
      const shape = shapeByName.get(name);
      return shape && name !== removedItem?.shape.name ? [shape.top] : [];
    });
    if (ownerTops.length > 0) {
      try {
        const aboveRow = grid0.rowAt(Math.min(...ownerTops)) - 1;
        if (aboveRow >= 0 && !candidates.includes(aboveRow)) candidates.push(aboveRow);
      } catch {
        // Grid always covers shape tops; ignore defensive failures.
      }
    }
    return candidates.map((rowIndex) => {
      const cell = sheet.getRangeByIndexes(rowIndex, columnIndex, 1, 1);
      cell.load("values,formulas,text,format/fill/color");
      return { rowIndex, columnIndex, cell };
    });
  });
  if (probeCells.length > 0) await context.sync();

  const oldHeadings: OldHeading[] = [];
  oldRecords.forEach(({ record }, index) => {
    const probes = probeCells[index];
    const exact = probes.find(({ cell }) => cell.values[0]?.[0] === record.text);
    const edited = probes.find(({ cell }, probeIndex) =>
      probeIndex === 0 &&
      cellHasContent(cell) &&
      headingFingerprintMatches(cell.format?.fill?.color, [
        record.fill,
        headingStyle.fill,
        LAYOUT_CONFIG.headingFillColor,
      ]));
    const found = exact ?? edited;
    if (!found) return;
    const address = rowAddress(found.rowIndex, found.columnIndex);
    const columnCount = record.columnCount ?? 1;
    oldHeadings.push({
      record,
      address,
      rowIndex: found.rowIndex,
      columnIndex: found.columnIndex,
      status: exact ? "owned" : "edited",
      formula: (() => {
        const rawFormula = found.cell.formulas[0]?.[0];
        if (!exact && typeof rawFormula === "string" && rawFormula.startsWith("=")) return rawFormula;
        return toLiteralCellFormula(exact ? record.text : String(found.cell.values[0]?.[0] ?? record.text));
      })(),
      displayText: exact
        ? record.text
        : String(found.cell.text?.[0]?.[0] ?? found.cell.values[0]?.[0] ?? record.text),
      fill: currentHeadingFill(found.cell.format?.fill?.color, record.fill, headingStyle.fill),
      clearRange: columnCount > 1
        ? `${address}:${String.fromCharCode(65 + found.columnIndex + columnCount - 1)}${found.rowIndex + 1}`
        : address,
    });
  });
  const ownedCellAddresses = new Set(oldHeadings.map((heading) => heading.address));

  // ----- Protected rows (user content) -----
  const protectedRows = new Set<number>();
  let lastContentRow = -1;
  if (!usedRange.isNullObject && usedRange.rowCount > 0) {
    const firstRow = usedRange.rowIndex;
    const finalRow = Math.min(MAX_ROW_INDEX + 1, firstRow + usedRange.rowCount);
    for (let start = firstRow; start < finalRow; start += CELL_SCAN_CHUNK) {
      const count = Math.min(CELL_SCAN_CHUNK, finalRow - start);
      const chunk = sheet.getRangeByIndexes(start, 0, count, 9);
      chunk.load("values,formulas");
      await context.sync();
      for (let offset = 0; offset < count; offset += 1) {
        const rowIndex = start + offset;
        for (let columnIndex = 0; columnIndex < 9; columnIndex += 1) {
          if (!rangeCellHasContent(chunk.values[offset]?.[columnIndex], chunk.formulas[offset]?.[columnIndex])) continue;
          if (ownedCellAddresses.has(`${String.fromCharCode(65 + columnIndex)}${rowIndex + 1}`)) continue;
          protectedRows.add(rowIndex);
          lastContentRow = Math.max(lastContentRow, rowIndex);
          break;
        }
      }
    }
  }
  const canvasLeft = anchors.left.left;
  const canvasRight = anchors.right.left + anchors.right.width;
  const scopeNames = new Set(scopeItems.map((item) => item.shape.name));
  const grid1 = metrics.grid;
  const protectedBands: PointBand[] = [];
  for (const shape of shapes.items) {
    if (scopeNames.has(shape.name)) continue;
    if (request.insert?.sourceShape && shape.id === request.insert.sourceShape.shapeId) continue;
    if (isManagedShapeName(shape.name) && !parseImageShapeName(shape.name)) continue;
    if (!(shape.left < canvasRight && shape.left + shape.width > canvasLeft)) continue;
    if (shape.width <= 0 || shape.height <= 0) continue;
    protectedBands.push({ top: shape.top, bottom: shape.top + shape.height });
    lastContentRow = Math.max(lastContentRow, grid1.lastRowCovering(shape.top, shape.top + shape.height));
  }

  // ----- Where the managed block starts -----
  const existingRows: number[] = [
    ...scopeItems.map((item) => grid1.rowAt(item.shape.top)),
    ...oldHeadings.map((heading) => heading.rowIndex),
  ];
  let startRow = existingRows.length > 0
    ? Math.min(...existingRows)
    : lastContentRow >= 0
      ? lastContentRow + 1 + DEFAULT_FLOW_SPACING.protectedGap
      : 0;
  if (adoptedHeader && createdName) {
    startRow = Math.min(startRow, adoptedHeader.rowIndex);
    // Order the new group by where its adopted header sits among existing groups.
    const existingTopByGroup = new Map<string, number>();
    for (const item of scopeItems) {
      const key = groupKeyByName.get(item.shape.name);
      if (key) existingTopByGroup.set(key, Math.min(existingTopByGroup.get(key) ?? Infinity, item.shape.top));
    }
    const createdKey = groupKeyByName.get(createdName);
    const current = groups();
    const position = new Map(current.map((group, index) => [group.key, index]));
    const topOf = (key: string) => existingTopByGroup.get(key) ??
      (key === createdKey ? grid1.top(adoptedHeader.rowIndex) : Infinity);
    groupOrder = current.map((group) => group.key)
      .sort((first, second) => topOf(first) - topOf(second) || (position.get(first)! - position.get(second)!));
  }

  // ----- Plan (load more rows on demand) -----
  const sizeOverrides = new Map<string, { width: number; height: number }>();
  for (const image of layoutImages) {
    if (image.preserveSize) sizeOverrides.set(image.name, { width: image.naturalWidth, height: image.naturalHeight });
  }
  const orderedGroups = groups();
  let plan: FlowPlan | undefined;
  for (let attempt = 0; attempt < 50 && !plan; attempt += 1) {
    try {
      plan = planFlowLayout({
        groups: orderedGroups,
        anchors,
        startRow,
        protectedRows,
        protectedBands,
        grid: metrics.grid,
        sizeOverrides,
      });
    } catch (error) {
      if (!(error instanceof RowGridExhaustedError)) throw error;
      await metrics.ensureRows(Math.max(error.neededRow + 500, metrics.loaded * 2));
    }
  }
  if (!plan) throw new ExcelServiceError("Could not plan evidence layout.");

  // ----- Heading destinations -----
  const oldHeadingByGroupModule = new Map<string, OldHeading>();
  for (const heading of oldHeadings) {
    const recordEntry = oldRecords.find(({ record }) => record === heading.record);
    if (!recordEntry) continue;
    for (const ownerName of recordEntry.ownerNames) {
      const key = groupKeyByName.get(ownerName);
      if (!key) continue;
      const mapKey = `${key}|${recordEntry.moduleId}`;
      if (!oldHeadingByGroupModule.has(mapKey)) oldHeadingByGroupModule.set(mapKey, heading);
    }
  }
  const destinationCells = plan.headings.map((heading) => {
    const cell = sheet.getRangeByIndexes(heading.row, heading.columnIndex, 1, 1);
    cell.load("values,formulas");
    return { heading, cell, address: rowAddress(heading.row, heading.columnIndex) };
  });
  if (destinationCells.length > 0) await context.sync();
  for (const { cell, address } of destinationCells) {
    if (cellHasContent(cell) && !ownedCellAddresses.has(address)) {
      throw new ExcelServiceError(`Heading cell ${address} contains user content.`);
    }
  }

  if (request.journal) {
    context.workbook.settings.add(ARRANGEMENT_JOURNAL_KEY, {
      version: 1,
      worksheetName: scenario.worksheetName,
      scenarioId: scenario.scenarioId,
      testTypeId,
      requestedOrder: request.requestedOrder ? [...request.requestedOrder] : null,
    } satisfies ArrangementJournal);
    await context.sync();
  }

  // ----- Apply -----
  if (createdName && request.insert) {
    const newShape = sourcePicture ? sourcePicture.copyTo(sheet) : shapes.addImage(request.insert.image.base64);
    newShape.name = createdName;
    newShape.altTextTitle = EVIDENCE_MODULES[request.insert.moduleId].displayName;
    shapeByName.set(createdName, newShape);
  }
  if (removedItem) {
    removedItem.shape.delete();
    const legacyCaption = shapes.getItemOrNullObject(
      captionShapeName(scenario.scenarioId, removedItem.moduleId, removedItem.sequence),
    );
    legacyCaption.load("name");
    await context.sync();
    if (!legacyCaption.isNullObject) legacyCaption.delete();
  }
  {
    for (const shape of shapes.items) {
      if (shape.name.startsWith(`EVH__${targetScenarioKey}__`) || shape.name.startsWith(`EVC__${targetScenarioKey}__`)) {
        shape.delete();
      }
    }
  }

  const headingByGroupModule = new Map<string, ManagedHeadingMetadata>();
  const destinationAddresses = new Set(destinationCells.map(({ address }) => address));
  for (const { heading, cell, address } of destinationCells) {
    const mapKey = `${heading.groupKey}|${heading.moduleId}`;
    const previous = oldHeadingByGroupModule.get(mapKey);
    const formula = previous ? previous.formula : toLiteralCellFormula(heading.text);
    cell.formulas = [[formula]];
    const fill = previous?.fill ?? headingStyle.fill;
    formatHeadingCell(cell, { fill });
    headingByGroupModule.set(mapKey, {
      fill,
      address,
      text: previous ? previous.displayText : heading.text,
      origin: previous?.record.origin === "adopted" ? "adopted" : "generated",
      columnCount: 1,
      rangeAddress: address,
      formula: previous?.status === "edited" ? previous.formula : undefined,
    });
  }
  const liveGroupKeys = new Set(plan.headings.map((heading) => heading.groupKey));
  for (const heading of oldHeadings) {
    if (destinationAddresses.has(heading.address)) continue;
    const recordEntry = oldRecords.find(({ record }) => record === heading.record);
    const groupStillExists = Boolean(recordEntry?.ownerNames.some((name) => {
      const key = groupKeyByName.get(name);
      return key !== undefined && liveGroupKeys.has(key);
    }));
    // A header the user wrote or edited is only cleared when its group moved it elsewhere.
    const userOwned = heading.status === "edited" || heading.record.origin === "adopted";
    if (userOwned && !groupStillExists) continue;
    sheet.getRange(heading.clearRange).clear("All");
  }

  const placementByName = new Map(plan.images.map((placement) => [placement.name, placement]));
  for (const image of layoutImages) {
    if (image.headerOnly) continue;
    const shape = shapeByName.get(image.name);
    const placement = placementByName.get(image.name);
    const metadata = metadataByName.get(image.name);
    if (!shape || !placement || !metadata) throw new ExcelServiceError(`Managed image "${image.name}" is missing.`);
    shape.lockAspectRatio = false;
    shape.left = placement.left;
    shape.top = placement.top;
    shape.width = placement.width;
    shape.height = placement.height;
    shape.lockAspectRatio = true;
    // Move with rows but never stretch when the tester resizes a row.
    shape.placement = "OneCell";
    shape.altTextDescription = JSON.stringify({
      version: MANAGED_METADATA_VERSION,
      testTypeId: metadata.testTypeId,
      caption: image.caption,
      side: image.moduleId === "GENERIC_SCREENSHOT" ? image.side ?? "left" : undefined,
      genericGroupId: image.genericGroupId,
      genericGroupHeader: image.genericGroupHeader,
      heading: headingByGroupModule.get(`${placement.groupKey}|${image.moduleId}`),
      conversionId: metadata.conversionId,
      sourceShapeId: metadata.sourceShapeId,
      conversionKind: metadata.conversionKind,
      unitId: metadata.unitId,
    } satisfies ManagedShapeMetadata);
  }

  const storedHeaders = headerEntries.map((entry) => {
    const key = groupKeyByName.get(headerOnlyName(entry.sequence));
    const heading = key ? headingByGroupModule.get(`${key}|GENERIC_SCREENSHOT`) : undefined;
    return { ...entry, address: heading?.address };
  });
  if (request.insertHeader || removedHeader || headerEntries.length > 0) {
    saveHeaderOnlyStore(context, headerStore, scope, storedHeaders);
  }

  const finalGroups = getEvidenceGroups(selectedModules, layoutImages, groupOrder);
  const manualOrder = request.requestedOrder === null
    ? null
    : request.requestedOrder !== undefined || storedOrder.length > 0 || Boolean(adoptedHeader && createdName)
      ? finalGroups.map((group) => group.key)
      : undefined;
  if (manualOrder !== undefined) saveSheetGroupOrder(context, groupOrderStore, scenario, manualOrder);
  if (request.journal) context.workbook.settings.add(ARRANGEMENT_JOURNAL_KEY, null);
  await context.sync();

  if (sourcePicture) {
    try {
      sourcePicture.delete();
      await context.sync();
    } catch {
      // The managed copy is already inserted; keep the temporary picture if cleanup fails.
    }
  }

  return {
    name: resultName,
    createdName,
    groups: finalGroups,
    hasManualOrder: Boolean(manualOrder?.length) || (manualOrder === undefined && storedOrder.length > 0),
  };
};

export const insertEvidence = async ({
  scenario,
  testTypeId,
  moduleId,
  image,
  caption,
  side,
  sourceShape,
  adoptedHeader,
}: InsertEvidenceInput): Promise<string> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");
  if (!isTestTypeId(testTypeId) || !TEST_TYPE_PROFILES[testTypeId].moduleIds.includes(moduleId)) {
    throw new ExcelServiceError("Evidence type is unavailable for selected test type.");
  }
  const effectiveCaption = moduleId === "GENERIC_SCREENSHOT" ? caption : "";
  if (moduleId === "GENERIC_SCREENSHOT" && side !== undefined && !isGenericSide(side)) {
    throw new ExcelServiceError("Invalid Generic Screenshot side.");
  }
  const effectiveSide: GenericSide = moduleId === "GENERIC_SCREENSHOT" ? side ?? "left" : "left";
  if (effectiveCaption.length > CAPTION_MAXIMUM_LENGTH) {
    throw new ExcelServiceError(`Caption exceeds ${CAPTION_MAXIMUM_LENGTH} characters.`);
  }

  let createdImageName: string | undefined;
  try {
    return await Excel.run(async (context) => {
      const result = await runReflow(context, {
        scenario,
        testTypeId,
        insert: { moduleId, caption: effectiveCaption, side: effectiveSide, image, sourceShape },
        adoptedHeader,
      });
      createdImageName = result.createdName;
      return result.name;
    });
  } catch (error) {
    if (createdImageName && isOfficeHostAvailable()) {
      try {
        await Excel.run(async (context) => {
          const imageShape = context.workbook.worksheets.getItem(scenario.worksheetName)
            .shapes.getItemOrNullObject(createdImageName!);
          imageShape.load("name");
          await context.sync();
          if (!imageShape.isNullObject) imageShape.delete();
          await context.sync();
        });
      } catch {
        // Cleanup is best effort; exact managed names prevent unrelated deletion.
      }
    }
    throw new ExcelServiceError(toMessage(error));
  }
};

/** Adds a Generic header row without a picture. Later screenshots with the same Header join it. */
export const insertHeaderOnly = async (
  scenario: ScenarioContext,
  testTypeId: TestTypeId,
  text: string,
): Promise<string> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");
  if (!isTestTypeId(testTypeId) || !TEST_TYPE_PROFILES[testTypeId].moduleIds.includes("GENERIC_SCREENSHOT")) {
    throw new ExcelServiceError("Headers are unavailable for selected test type.");
  }
  if (text.trim() === "") throw new ExcelServiceError("Enter Header text first.");
  if (text.length > CAPTION_MAXIMUM_LENGTH) {
    throw new ExcelServiceError(`Header exceeds ${CAPTION_MAXIMUM_LENGTH} characters.`);
  }
  return Excel.run(async (context) => (await runReflow(context, {
    scenario,
    testTypeId,
    insertHeader: { text },
  })).name).catch((error: unknown) => {
    throw new ExcelServiceError(toMessage(error));
  });
};

export interface EvidenceArrangement {
  groups: EvidenceGroupDescriptor[];
  hasManualOrder: boolean;
}

export const readEvidenceArrangement = async (
  scenario: ScenarioContext,
  testTypeId: TestTypeId,
): Promise<EvidenceArrangement> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");
  if (!isTestTypeId(testTypeId)) throw new ExcelServiceError("Invalid test type.");

  return Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getItem(scenario.worksheetName);
    const shapes = sheet.shapes;
    const scope = arrangementScope(scenario, testTypeId);
    const { order } = await loadSheetGroupOrder(context, scenario);
    const headerStore = await loadHeaderOnlyStore(context);
    shapes.load("items/name,items/width,items/height,items/altTextDescription");
    await context.sync();

    const targetScenarioKey = scenarioKey(scenario.scenarioId);
    const layoutImages: LayoutImage[] = [];
    const metadataByName = new Map<string, ManagedShapeMetadata>();
    for (const shape of shapes.items) {
      const parsed = parseImageShapeName(shape.name);
      if (parsed?.scenarioKey !== targetScenarioKey) continue;
      const metadata = parseManagedMetadata(shape.altTextDescription ?? "", parsed.moduleId);
      metadataByName.set(shape.name, metadata);
      layoutImages.push({
        name: shape.name,
        moduleId: parsed.moduleId,
        sequence: parsed.sequence,
        naturalWidth: shape.width,
        naturalHeight: shape.height,
        caption: metadata.caption,
        side: metadata.side,
        genericGroupId: metadata.genericGroupId,
        genericGroupHeader: metadata.genericGroupHeader,
      });
    }
    for (const entry of headerEntriesFor(headerStore, scope)) {
      const name = headerOnlyName(entry.sequence);
      metadataByName.set(name, {
        version: MANAGED_METADATA_VERSION,
        testTypeId: entry.testTypeId,
        caption: entry.text,
        side: "left",
        genericGroupId: headerOnlyGroupId(entry.sequence),
        genericGroupHeader: entry.text,
      });
      layoutImages.push({
        name,
        moduleId: "GENERIC_SCREENSHOT",
        sequence: entry.sequence,
        naturalWidth: 1,
        naturalHeight: 1,
        caption: entry.text,
        side: "left",
        genericGroupId: headerOnlyGroupId(entry.sequence),
        genericGroupHeader: entry.text,
        headerOnly: true,
      });
    }
    resolveGenericGroups(layoutImages, metadataByName);
    const selectedModules = [...new Set(layoutImages.map((layoutImage) => layoutImage.moduleId))];
    const convertedKeys = new Set(
      getEvidenceLayoutGroups(selectedModules, layoutImages, order)
        .filter((group) => group.rows.flat().some(
          (image) => Boolean(metadataByName.get(image.name)?.conversionId),
        ))
        .map((group) => group.key),
    );
    return {
      groups: getEvidenceGroups(selectedModules, layoutImages, order)
        .map((group) => ({ ...group, converted: convertedKeys.has(group.key) })),
      hasManualOrder: order.length > 0,
    };
  }).catch((error: unknown) => {
    throw new ExcelServiceError(toMessage(error));
  });
};

const updateEvidenceArrangement = async (
  scenario: ScenarioContext,
  testTypeId: TestTypeId,
  requestedOrder: readonly string[] | null,
): Promise<EvidenceArrangement> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");
  if (!isTestTypeId(testTypeId)) throw new ExcelServiceError("Invalid test type.");
  const normalizedRequest = requestedOrder === null ? null : normalizeGroupOrder(requestedOrder);
  if (requestedOrder !== null && !normalizedRequest) {
    throw new ExcelServiceError("Invalid evidence arrangement.");
  }

  return Excel.run(async (context) => {
    const journalSetting = context.workbook.settings.getItemOrNullObject(ARRANGEMENT_JOURNAL_KEY);
    journalSetting.load("value");
    await context.sync();
    const arrangementJournal = journalSetting.isNullObject
      ? undefined
      : parseArrangementJournal(journalSetting.value);
    if (
      arrangementJournal &&
      (arrangementJournal.worksheetName !== scenario.worksheetName ||
        arrangementJournal.scenarioId !== scenario.scenarioId)
    ) {
      throw new ExcelServiceError(
        "Another evidence arrangement was interrupted. Return to that scenario and apply it again.",
      );
    }
    const effectiveRequest = arrangementJournal ? arrangementJournal.requestedOrder : normalizedRequest;
    const result = await runReflow(context, {
      scenario,
      testTypeId,
      requestedOrder: effectiveRequest,
      journal: true,
    });
    if (result.groups.length === 0) throw new ExcelServiceError("No evidence exists to arrange.");
    return { groups: result.groups, hasManualOrder: effectiveRequest !== null };
  }).catch((error: unknown) => {
    throw new ExcelServiceError(toMessage(error));
  });
};

export const applyEvidenceArrangement = async (
  scenario: ScenarioContext,
  testTypeId: TestTypeId,
  order: readonly string[],
): Promise<EvidenceArrangement> => updateEvidenceArrangement(scenario, testTypeId, order);

export const resetEvidenceArrangement = async (
  scenario: ScenarioContext,
  testTypeId: TestTypeId,
): Promise<EvidenceArrangement> => updateEvidenceArrangement(scenario, testTypeId, null);

/** Re-applies the layout without adding or removing anything (fixes manual drift). */
export const tidyEvidence = async (
  scenario: ScenarioContext,
  testTypeId: TestTypeId,
): Promise<number> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");
  return Excel.run(async (context) => (await runReflow(context, { scenario, testTypeId })).groups.length)
    .catch((error: unknown) => {
      throw new ExcelServiceError(toMessage(error));
    });
};

export const removeLastInsertedEvidence = async (
  scenario: ScenarioContext,
  testTypeId: TestTypeId,
): Promise<string> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");
  return Excel.run(async (context) => (await runReflow(context, {
    scenario,
    testTypeId,
    removeLatest: true,
  })).name).catch((error: unknown) => {
    throw new ExcelServiceError(toMessage(error));
  });
};

export const readHeadingStyle = async (): Promise<HeadingStyle> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");
  return Excel.run((context) => loadHeadingStyle(context)).catch((error: unknown) => {
    throw new ExcelServiceError(toMessage(error));
  });
};

/** Saves the workbook's color for headers created from now on. Existing headers keep theirs. */
export const updateHeadingStyle = async (fill: string): Promise<HeadingStyle> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");
  const normalized = normalizeHeadingFill(fill);
  if (!normalized) throw new ExcelServiceError("Invalid header color.");
  const style: HeadingStyle = { fill: normalized };
  return Excel.run(async (context) => {
    saveHeadingStyle(context, style);
    await context.sync();
    return style;
  }).catch((error: unknown) => {
    throw new ExcelServiceError(toMessage(error));
  });
};

/**
 * Recolors the add-in's headers inside the current Excel selection. Other selected cells are
 * never touched. Returns how many headers changed.
 */
export const applyHeadingColorToSelection = async (
  scenario: ScenarioContext,
  fill: string,
): Promise<number> => {
  if (!isOfficeHostAvailable()) throw new ExcelServiceError("Excel host is unavailable.");
  const normalized = normalizeHeadingFill(fill);
  if (!normalized) throw new ExcelServiceError("Invalid header color.");
  return Excel.run(async (context) => {
    const selection = context.workbook.getSelectedRange();
    const selectionSheet = selection.worksheet;
    selection.load("rowIndex,columnIndex,rowCount,columnCount");
    selectionSheet.load("name");
    const sheet = context.workbook.worksheets.getItem(scenario.worksheetName);
    const shapes = sheet.shapes;
    shapes.load("items/name,items/altTextDescription");
    const headerStore = await loadHeaderOnlyStore(context);
    await context.sync();
    if (selectionSheet.name !== scenario.worksheetName) {
      throw new ExcelServiceError("Select header cells on this scenario sheet first.");
    }
    const inSelection = (address: string): boolean => {
      const cell = parseCellAddress(address);
      return Boolean(cell &&
        cell.rowIndex >= selection.rowIndex && cell.rowIndex < selection.rowIndex + selection.rowCount &&
        cell.columnIndex >= selection.columnIndex && cell.columnIndex < selection.columnIndex + selection.columnCount);
    };
    const targetScenarioKey = scenarioKey(scenario.scenarioId);
    const owners = new Map<string, Array<{ shape: Excel.Shape; metadata: ManagedShapeMetadata }>>();
    for (const shape of shapes.items) {
      const parsed = parseImageShapeName(shape.name);
      if (parsed?.scenarioKey !== targetScenarioKey) continue;
      const metadata = parseManagedMetadata(shape.altTextDescription ?? "", parsed.moduleId);
      const heading = metadata.heading;
      if (!heading || !inSelection(heading.address)) continue;
      owners.set(heading.address, [...(owners.get(heading.address) ?? []), { shape, metadata }]);
    }
    for (const entry of headerEntriesFor(headerStore, scenario)) {
      if (entry.address && inSelection(entry.address)) {
        if (!owners.has(entry.address)) owners.set(entry.address, []);
      }
    }
    if (owners.size === 0) {
      throw new ExcelServiceError("No add-in headers are in the selection. Select the gray header cells first.");
    }
    const cells = [...owners.keys()].map((address) => {
      const cell = sheet.getRange(address);
      cell.load("values,format/fill/color");
      return { address, cell };
    });
    await context.sync();
    let changed = 0;
    for (const { address, cell } of cells) {
      // Only recolor cells that still hold the add-in header (or the tester's edit of it).
      if (!cellHasContent(cell)) continue;
      formatHeadingCell(cell, { fill: normalized });
      for (const { shape, metadata } of owners.get(address) ?? []) {
        shape.altTextDescription = JSON.stringify({
          ...metadata,
          heading: { ...metadata.heading!, fill: normalized },
        } satisfies ManagedShapeMetadata);
      }
      changed += 1;
    }
    await context.sync();
    return changed;
  }).catch((error: unknown) => {
    throw new ExcelServiceError(toMessage(error));
  });
};
