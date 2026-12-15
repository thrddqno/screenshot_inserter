import { useEffect, useMemo, useRef, useState } from "react";
import { EVIDENCE_MODULES } from "../config/evidenceModules";
import {
  convertExistingEvidence,
  getWorkbookPicturePreview,
  inferExistingHeaderModule,
  readExistingPictureCandidate,
  readSelectedExistingHeader,
  scanExistingEvidence,
  watchPictureSelection,
} from "../services/excelService";
import type {
  ExistingEvidenceScan,
  ExistingEvidenceConversionResult,
  ExistingHeaderReference,
  ModuleId,
  PendingImage,
  ScenarioContext,
  TestTypeId,
} from "../types/evidence";

type ConversionMode = "pictures" | "headerless" | "header";

interface ExistingEvidenceConverterProps {
  scenario: ScenarioContext;
  testTypeId: TestTypeId;
  testTypeName: string;
  moduleIds: readonly ModuleId[];
  onAdoptHeader: (header: ExistingHeaderReference, moduleId: ModuleId) => void;
  onConverted: (result: ExistingEvidenceConversionResult) => void;
  onBack: () => void;
}

const message = (error: unknown): string => error instanceof Error ? error.message : String(error);

export default function ExistingEvidenceConverter({
  scenario,
  testTypeId,
  testTypeName,
  moduleIds,
  onAdoptHeader,
  onConverted,
  onBack,
}: ExistingEvidenceConverterProps) {
  const [mode, setMode] = useState<ConversionMode>("pictures");
  const [moduleId, setModuleId] = useState<ModuleId>(moduleIds[0]);
  const [scan, setScan] = useState<ExistingEvidenceScan | null>(null);
  const [headerlessPictures, setHeaderlessPictures] = useState<ExistingEvidenceScan["pictures"]>([]);
  const [pickingPictures, setPickingPictures] = useState(false);
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());
  const [previews, setPreviews] = useState<Map<string, PendingImage>>(new Map());
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string>();
  const [progress, setProgress] = useState<string>();
  const previewsRef = useRef(previews);

  useEffect(() => {
    previewsRef.current = previews;
  }, [previews]);

  useEffect(() => () => {
    previewsRef.current.forEach((preview) => URL.revokeObjectURL(preview.previewUrl));
  }, []);

  const replacePreviews = (next: Map<string, PendingImage>) => {
    setPreviews((current) => {
      current.forEach((preview, shapeId) => {
        if (next.get(shapeId)?.previewUrl !== preview.previewUrl) URL.revokeObjectURL(preview.previewUrl);
      });
      return next;
    });
  };

  const availablePictures = mode === "headerless" ? headerlessPictures : scan?.pictures ?? [];
  const selectedPictures = useMemo(
    () => availablePictures.filter((picture) => selectedIds.has(picture.shapeId)),
    [availablePictures, selectedIds],
  );

  useEffect(() => {
    if (mode !== "headerless" || !pickingPictures) return;
    let disposed = false;
    let stopWatching: (() => Promise<void>) | undefined;
    void watchPictureSelection(async (picture) => {
      if (disposed) return;
      try {
        const candidate = await readExistingPictureCandidate(scenario, picture);
        const preview = await getWorkbookPicturePreview(candidate);
        if (disposed) {
          URL.revokeObjectURL(preview.previewUrl);
          return;
        }
        setHeaderlessPictures((current) => current.some((item) => item.shapeId === candidate.shapeId)
          ? current
          : [...current, candidate].sort((first, second) => first.top - second.top || first.left - second.left));
        setSelectedIds((current) => new Set(current).add(candidate.shapeId));
        setPreviews((current) => {
          const previous = current.get(candidate.shapeId);
          if (previous && previous.previewUrl !== preview.previewUrl) URL.revokeObjectURL(previous.previewUrl);
          return new Map(current).set(candidate.shapeId, preview);
        });
        setError(undefined);
      } catch (cause) {
        if (!disposed) setError(message(cause));
      }
    }).then((watcher) => {
      if (disposed) void watcher.stop();
      else stopWatching = watcher.stop;
    }).catch((cause) => {
      if (!disposed) setError(message(cause));
    });
    return () => {
      disposed = true;
      if (stopWatching) void stopWatching().catch(() => undefined);
    };
  }, [mode, pickingPictures, scenario]);

  const readSelection = async () => {
    if (mode === "headerless") {
      setPickingPictures((current) => !current);
      setError(undefined);
      return;
    }
    setBusy(true);
    setProgress("Scanning worksheet…");
    setError(undefined);
    try {
      const header = await readSelectedExistingHeader(scenario);
      const inferred = inferExistingHeaderModule(header.text, moduleIds);
      setModuleId(inferred);
      if (mode === "header") {
        setScan({ header, pictures: [] });
        setSelectedIds(new Set());
      } else {
        const result = await scanExistingEvidence(header, inferred);
        setScan(result);
        setSelectedIds(new Set(result.pictures.map((picture) => picture.shapeId)));
        const loaded = await Promise.all(result.pictures.map(async (picture) => {
          try {
            return [picture.shapeId, await getWorkbookPicturePreview(picture)] as const;
          } catch {
            return undefined;
          }
        }));
        replacePreviews(new Map(loaded.filter((item): item is NonNullable<typeof item> => Boolean(item))));
      }
    } catch (cause) {
      setScan(null);
      setError(message(cause));
    } finally {
      setBusy(false);
      setProgress(undefined);
    }
  };

  const rescan = async (nextModuleId: ModuleId) => {
    setModuleId(nextModuleId);
    if (!scan || mode === "header" || mode === "headerless") return;
    setBusy(true);
    setProgress("Scanning worksheet…");
    setError(undefined);
    try {
      const result = await scanExistingEvidence(scan.header, nextModuleId);
      setScan(result);
      setSelectedIds(new Set(result.pictures.map((picture) => picture.shapeId)));
      const loaded = await Promise.all(result.pictures.map(async (picture) => {
        try {
          return [picture.shapeId, await getWorkbookPicturePreview(picture)] as const;
        } catch {
          return undefined;
        }
      }));
      replacePreviews(new Map(loaded.filter((item): item is NonNullable<typeof item> => Boolean(item))));
    } catch (cause) {
      setError(message(cause));
    } finally {
      setBusy(false);
      setProgress(undefined);
    }
  };

  const convert = async () => {
    if (mode !== "headerless" && !scan) return;
    setBusy(true);
    setProgress("Validating and converting in place…");
    setError(undefined);
    try {
      const result = await convertExistingEvidence({
        scenario,
        testTypeId,
        moduleId,
        header: mode === "headerless" ? undefined : scan?.header,
        pictures: selectedPictures,
      });
      onConverted(result);
    } catch (cause) {
      setError(message(cause));
    } finally {
      setBusy(false);
      setProgress(undefined);
    }
  };

  return (
    <main className="app-shell arranger-shell">
      <header className="arranger-header">
        <button className="button button-secondary back-button" type="button" disabled={busy} onClick={onBack}>← Back</button>
        <p className="eyebrow">{scenario.scenarioId} · {testTypeName}</p>
        <h1 className="content-title">Convert Existing Evidence</h1>
        <p className="arranger-instructions">
          {mode === "headerless"
            ? "Pick existing worksheet pictures, then review and convert them in place."
            : "Select a worksheet header in A:D or F:I, then review what the add-in found."}
        </p>
      </header>

      <section className="panel converter-controls">
        <label className="field">
          <span>Conversion</span>
          <select value={mode} disabled={busy} onChange={(event) => {
            const nextMode = event.target.value as ConversionMode;
            setMode(nextMode);
            if (nextMode === "headerless" && EVIDENCE_MODULES[moduleId].showHeading) {
              const firstHeaderless = moduleIds.find((id) => !EVIDENCE_MODULES[id].showHeading);
              if (firstHeaderless) setModuleId(firstHeaderless);
            }
            setScan(null);
            setPickingPictures(false);
            setError(undefined);
          }}>
            <option value="pictures">Header and pictures</option>
            {moduleIds.some((id) => !EVIDENCE_MODULES[id].showHeading)
              ? <option value="headerless">Pictures without header</option>
              : null}
            <option value="header">Header for next insertion</option>
          </select>
        </label>
        <label className="field">
          <span>Evidence Type</span>
          <select value={moduleId} disabled={busy} onChange={(event) => void rescan(event.target.value as ModuleId)}>
            {moduleIds
              .filter((id) => mode !== "headerless" || !EVIDENCE_MODULES[id].showHeading)
              .map((id) => <option key={id} value={id}>{EVIDENCE_MODULES[id].displayName}</option>)}
          </select>
        </label>
        <button className="button button-secondary" type="button" disabled={busy} onClick={() => void readSelection()}>
          {mode === "headerless"
            ? pickingPictures ? "Stop picking pictures" : "Pick pictures on worksheet"
            : scan ? "Read selected header again" : "Read selected header"}
        </button>
      </section>

      {scan ? (
        <section className="panel converter-review">
          <h2>{scan.header.text}</h2>
          <p className="converter-address">{scan.header.address}</p>
          {mode === "pictures" ? (
            scan.pictures.length > 0 ? (
              <ul className="converter-picture-list">
                {scan.pictures.map((picture) => (
                  <li key={picture.shapeId}>
                    <label>
                      <input
                        type="checkbox"
                        checked={selectedIds.has(picture.shapeId)}
                        disabled={busy}
                        onChange={(event) => setSelectedIds((current) => {
                          const next = new Set(current);
                          if (event.target.checked) next.add(picture.shapeId);
                          else next.delete(picture.shapeId);
                          return next;
                        })}
                      />
                      {previews.get(picture.shapeId) ? <img src={previews.get(picture.shapeId)!.previewUrl} alt="" /> : null}
                      <span><strong>{picture.name}</strong><small>{Math.round(picture.width)} × {Math.round(picture.height)}</small></span>
                    </label>
                  </li>
                ))}
              </ul>
            ) : scan?.managedCount
              ? (
                <p className="empty-arranger">
                  Already managed: {scan.managedCount} screenshot{scan.managedCount === 1 ? "" : "s"} under this header.
                  Nothing left to convert.
                </p>
              )
              : <p className="empty-arranger">No pictures were found below this header before the next header.</p>
          ) : <p className="converter-note">The next screenshot you insert will use this worksheet header and convert it to managed formatting.</p>}
        </section>
      ) : null}

      {mode === "headerless" && headerlessPictures.length > 0 ? (
        <section className="panel converter-review">
          <h2>Pictures without header</h2>
          <ul className="converter-picture-list">
            {headerlessPictures.map((picture) => (
              <li key={picture.shapeId}>
                <label>
                  <input
                    type="checkbox"
                    checked={selectedIds.has(picture.shapeId)}
                    disabled={busy}
                    onChange={(event) => setSelectedIds((current) => {
                      const next = new Set(current);
                      if (event.target.checked) next.add(picture.shapeId);
                      else next.delete(picture.shapeId);
                      return next;
                    })}
                  />
                  {previews.get(picture.shapeId) ? <img src={previews.get(picture.shapeId)!.previewUrl} alt="" /> : null}
                  <span><strong>{picture.name}</strong><small>{Math.round(picture.width)} × {Math.round(picture.height)}</small></span>
                </label>
              </li>
            ))}
          </ul>
        </section>
      ) : null}

      {(scan || mode === "headerless") && mode !== "header" && selectedPictures.length > 0 ? (
        <p className="converter-note" role="status">
          {selectedPictures.length} selected picture{selectedPictures.length === 1 ? "" : "s"}
          {mode === "headerless" ? " will" : " and header will"} stay in their current worksheet positions.
        </p>
      ) : null}

      {error ? <div className="message message-error" role="alert">{error}</div> : null}
      {progress ? <div className="message" role="status">{progress}</div> : null}
      <div className="arranger-actions">
        {mode === "header" ? (
          <button className="button button-primary" type="button" disabled={busy || !scan} onClick={() => scan && onAdoptHeader(scan.header, moduleId)}>
            Use for next insertion
          </button>
        ) : (
          <button className="button button-primary" type="button" disabled={busy || selectedPictures.length === 0} onClick={() => void convert()}>
            Convert {selectedPictures.length || ""} in place
          </button>
        )}
      </div>
    </main>
  );
}
