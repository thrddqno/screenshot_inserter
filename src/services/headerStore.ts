import { isTestTypeId } from "../config/testTypeProfiles";
import type { EvidenceArrangementScope } from "./evidenceArrangement";

/**
 * Headers inserted without a picture have no shape to carry metadata, so they live in
 * workbook settings. Each entry anchors a Generic group; later screenshots with the same
 * exact Header text join it.
 */
export const HEADER_ONLY_KEY = "testEvidenceInserter.headerOnlyEntries";
const VERSION = 1;
const MAX_ENTRIES = 2_000;
const MAX_TEXT = 500;

export interface HeaderOnlyEntry extends EvidenceArrangementScope {
  sequence: number;
  text: string;
  /** Last worksheet address the add-in wrote this header to (A or F column). */
  address?: string;
}

export interface HeaderOnlyStore {
  version: 1;
  entries: HeaderOnlyEntry[];
}

const emptyStore = (): HeaderOnlyStore => ({ version: VERSION, entries: [] });

export const parseHeaderOnlyStore = (value: unknown): HeaderOnlyStore => {
  let candidate = value;
  if (typeof candidate === "string") {
    try {
      candidate = JSON.parse(candidate) as unknown;
    } catch {
      return emptyStore();
    }
  }
  if (!candidate || typeof candidate !== "object") return emptyStore();
  const stored = candidate as { version?: unknown; entries?: unknown };
  if (stored.version !== VERSION || !Array.isArray(stored.entries)) return emptyStore();
  const entries: HeaderOnlyEntry[] = [];
  for (const raw of stored.entries.slice(0, MAX_ENTRIES)) {
    if (!raw || typeof raw !== "object") continue;
    const entry = raw as Partial<HeaderOnlyEntry>;
    if (
      typeof entry.worksheetName !== "string" || !entry.worksheetName ||
      typeof entry.scenarioId !== "string" || !entry.scenarioId ||
      !isTestTypeId(entry.testTypeId) ||
      !Number.isInteger(entry.sequence) || (entry.sequence ?? 0) <= 0 ||
      typeof entry.text !== "string" || entry.text.trim() === "" || entry.text.length > MAX_TEXT
    ) continue;
    entries.push({
      worksheetName: entry.worksheetName,
      scenarioId: entry.scenarioId,
      testTypeId: entry.testTypeId,
      sequence: entry.sequence!,
      text: entry.text,
      address: typeof entry.address === "string" && /^[AF][1-9]\d{0,6}$/.test(entry.address)
        ? entry.address
        : undefined,
    });
  }
  return { version: VERSION, entries };
};

/** Headers belong to the sheet's shared layout, whichever test type created them. */
const inScope = (entry: EvidenceArrangementScope, scope: Pick<EvidenceArrangementScope, "worksheetName" | "scenarioId">): boolean =>
  entry.worksheetName === scope.worksheetName &&
  entry.scenarioId === scope.scenarioId;

export const headerEntriesFor = (
  store: HeaderOnlyStore,
  scope: Pick<EvidenceArrangementScope, "worksheetName" | "scenarioId">,
): HeaderOnlyEntry[] =>
  store.entries.filter((entry) => inScope(entry, scope));

/** All header sequences for a scenario regardless of test type, so sequences never collide. */
export const headerSequencesForScenario = (store: HeaderOnlyStore, worksheetName: string, scenarioId: string): number[] =>
  store.entries
    .filter((entry) => entry.worksheetName === worksheetName && entry.scenarioId === scenarioId)
    .map((entry) => entry.sequence);

export const loadHeaderOnlyStore = async (context: Excel.RequestContext): Promise<HeaderOnlyStore> => {
  const setting = context.workbook.settings.getItemOrNullObject(HEADER_ONLY_KEY);
  setting.load("value");
  await context.sync();
  return setting.isNullObject ? emptyStore() : parseHeaderOnlyStore(setting.value);
};

export const saveHeaderOnlyStore = (
  context: Excel.RequestContext,
  store: HeaderOnlyStore,
  scope: Pick<EvidenceArrangementScope, "worksheetName" | "scenarioId">,
  scopedEntries: readonly HeaderOnlyEntry[],
): void => {
  const others = store.entries.filter((entry) => !inScope(entry, scope));
  context.workbook.settings.add(HEADER_ONLY_KEY, {
    version: VERSION,
    entries: [...others, ...scopedEntries].slice(-MAX_ENTRIES),
  } satisfies HeaderOnlyStore);
};

export const headerOnlyName = (sequence: number): string => `EVHDR__${String(sequence).padStart(3, "0")}`;
export const headerOnlyGroupId = (sequence: number): string => `header:${sequence}`;
