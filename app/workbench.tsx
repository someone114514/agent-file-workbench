"use client";

import {
  Bot,
  ChevronDown,
  Clock3,
  Download,
  FileImage,
  FileSpreadsheet,
  FileText,
  Files,
  History,
  Image as ImageIcon,
  LockKeyhole,
  Menu,
  MoreHorizontal,
  Plus,
  Presentation,
  Redo2,
  RotateCcw,
  ScanSearch,
  ShieldCheck,
  Sparkles,
  Table2,
  Trash2,
  Undo2,
  Upload,
  Video,
  WandSparkles,
  X,
} from "lucide-react";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  demoFiles,
  demoHistory,
  demoInspection,
  operationsFiles,
  operationsHistory,
} from "../lib/demo-data";
import {
  convertDocxToPdf,
  downloadBlob,
  extractContent,
  formatDocx,
  inspectBlob,
  organizePdf,
  transformImage,
  transformText,
  type DocumentFormatOptions,
  type DocumentPreset,
} from "../lib/engines";
import {
  analyzeDataFrame,
  createSpreadsheetWorkbook,
  convertDataFrame,
  patchSpreadsheet,
  type DataFrameSource,
  type DataQuery,
  type SpreadsheetWorkbookSpec,
} from "../lib/dataframe-engine";
import {
  convertDocx,
  convertTextToDocx,
  extractPdfPages,
  mergeDocx,
  mergePdfs,
  patchDocx,
  patchPdf,
  type DocumentPatch,
} from "../lib/document-engines";
import {
  FILE_ACCEPT,
  detectFileKind,
  formatBytes,
  type Inspection,
  type OperationRecord,
  type WorkspaceFile,
} from "../lib/types";
import {
  getFileBlob,
  loadFiles,
  loadHistory,
  resetWorkspace,
  saveFile,
  saveHistory,
} from "../lib/workspace-store";
import { WebMCPTools, type ToolDefinition } from "./webmcp-tools";

const actionSets = {
  docx: [
    ["Inspect", "Structure & risks", ScanSearch],
    ["Format", "Research preset", Sparkles],
    ["Validate", "Compatibility", ShieldCheck],
    ["Export", "DOCX copy", Download],
  ],
  pdf: [
    ["Inspect", "Pages & security", ScanSearch],
    ["Organize", "Rotate first page", Redo2],
    ["Validate", "Blank pages", ShieldCheck],
    ["Export", "PDF copy", Download],
  ],
  table: [
    ["Inspect", "Schema & sample", ScanSearch],
    ["Query", "Profile · group · aggregate", Table2],
    ["Validate", "Data quality", ShieldCheck],
    ["Export", "Source copy", Download],
  ],
  image: [
    ["Inspect", "Dimensions & color", ScanSearch],
    ["Transform", "Resize to WebP", ImageIcon],
    ["Validate", "Browser decode", ShieldCheck],
    ["Export", "Optimized image", Download],
  ],
  text: [
    ["Inspect", "Structure & syntax", ScanSearch],
    ["Transform", "Convert format", WandSparkles],
    ["Validate", "Parse locally", ShieldCheck],
    ["Export", "Converted text", Download],
  ],
  pptx: [
    ["Inspect", "Slides & notes", ScanSearch],
    ["Extract", "Text & media list", Presentation],
    ["Validate", "Compatibility", ShieldCheck],
    ["Export", "Source copy", Download],
  ],
  media: [
    ["Inspect", "Container metadata", ScanSearch],
    ["Probe", "Native browser read", Video],
    ["Validate", "Playback support", ShieldCheck],
    ["Export", "Source copy", Download],
  ],
} as const;

const toolLabels = {
  docx: "Document tools",
  pdf: "PDF tools",
  table: "Data tools",
  image: "Image tools",
  text: "Text tools",
  pptx: "Presentation tools",
  media: "Media tools",
};
const icons = {
  docx: FileText,
  pdf: Files,
  table: FileSpreadsheet,
  image: FileImage,
  text: FileText,
  pptx: Presentation,
  media: Video,
};

const emptyInspection: Inspection = {
  title: "Workspace ready",
  facts: [],
  warnings: [],
  preview: "Drop a file to reveal the tools for its format.",
};

export function Workbench() {
  const [workspace, setWorkspace] = useState<"research" | "operations">(
    "research",
  );
  const [files, setFiles] = useState<WorkspaceFile[]>([]);
  const [activeId, setActiveId] = useState("");
  const [history, setHistory] = useState<OperationRecord[]>([]);
  const [inspection, setInspection] = useState<Inspection>(emptyInspection);
  const [notice, setNotice] = useState("Quick workspace ready");
  const [busy, setBusy] = useState(false);
  const [mobileFiles, setMobileFiles] = useState(false);
  const [detailsOpen, setDetailsOpen] = useState(false);
  const [supportsWebMCP, setSupportsWebMCP] = useState(false);
  const [findText, setFindText] = useState("");
  const [replacementText, setReplacementText] = useState("");
  const [documentText, setDocumentText] = useState("");
  const [pageText, setPageText] = useState("");
  const [pageOrder, setPageOrder] = useState("");
  const inputRef = useRef<HTMLInputElement>(null);
  const activeFile = files.find((file) => file.id === activeId) ?? files[0];
  const isQuickWorkspace = files.length === 0 || files.some((file) => !file.demo);

  const resolveFile = useCallback((fileId?: string) => {
    const target = fileId ? files.find((file) => file.id === fileId) : activeFile;
    if (!target) throw new Error(fileId ? `File ${fileId} does not exist in this workspace.` : "No file is selected.");
    return target;
  }, [activeFile, files]);

  useEffect(() => {
    Promise.all([loadFiles(), loadHistory()]).then(
      ([storedFiles, storedHistory]) => {
        if (storedFiles.length) {
          setFiles(storedFiles);
          setHistory(storedHistory);
          setActiveId(storedFiles[0].id);
          setNotice("Local workspace restored");
        } else {
          setFiles([]);
          setHistory([]);
          setActiveId("");
          setInspection(emptyInspection);
        }
      },
    );
  }, []);

  useEffect(() => {
    queueMicrotask(() => setSupportsWebMCP("modelContext" in document));
  }, []);

  useEffect(() => {
    if (!notice) return;
    const timer = window.setTimeout(() => setNotice(""), 4500);
    return () => window.clearTimeout(timer);
  }, [notice]);

  const addFiles = useCallback(async (incoming: FileList | null) => {
    if (!incoming?.length) return;
    setBusy(true);
    const additions: WorkspaceFile[] = [];
    for (const file of Array.from(incoming)) {
      const meta: WorkspaceFile = {
        id: crypto.randomUUID(),
        name: file.name,
        mime: file.type || "application/octet-stream",
        size: file.size,
        kind: detectFileKind(file.name, file.type),
        version: 1,
        createdAt: Date.now(),
        updatedAt: Date.now(),
      };
      await saveFile(meta, file);
      const record: OperationRecord = {
        id: crypto.randomUUID(),
        fileId: meta.id,
        actor: "local",
        operation: "file_import",
        summary: `Imported ${meta.name}`,
        fromVersion: 0,
        toVersion: 1,
        timestamp: Date.now(),
      };
      await saveHistory(record);
      additions.push(meta);
    }
    setFiles((current) => [
      ...current.filter((file) => !file.demo),
      ...additions,
    ]);
    setHistory(await loadHistory());
    setActiveId(additions[0].id);
    setMobileFiles(false);
    setNotice(
      `${additions.length} file${additions.length > 1 ? "s" : ""} saved locally`,
    );
    setBusy(false);
  }, []);

  const recordOperation = useCallback(
    async (
      operation: string,
      summary: string,
      actor: OperationRecord["actor"] = "human",
      output?: Blob,
      changes?: Partial<WorkspaceFile>,
      warnings?: string[],
      targetFile?: WorkspaceFile,
    ) => {
      const target = targetFile ?? activeFile;
      if (!target) return;
      const fromVersion = target.version;
      const toVersion = ["inspect", "extract", "data_analysis", "preview", "validate", "export", "rename"].includes(operation)
        ? fromVersion
        : fromVersion + 1;
      const next = {
        ...target,
        ...changes,
        version: toVersion,
        size: output?.size ?? target.size,
        updatedAt: Date.now(),
      };
      if (!target.demo) await saveFile(next, output);
      const record: OperationRecord = {
        id: crypto.randomUUID(),
        fileId: target.id,
        actor,
        operation,
        summary,
        fromVersion,
        toVersion,
        timestamp: Date.now(),
        warnings,
      };
      if (!target.demo) await saveHistory(record);
      setFiles((current) =>
        current.map((file) => (file.id === target.id ? next : file)),
      );
      setHistory((current) => [record, ...current]);
      setNotice(summary);
      return next;
    },
    [activeFile],
  );

  const createDerivedFile = useCallback(
    async (blob: Blob, name: string, summary: string, actor: OperationRecord["actor"] = "agent") => {
      const now = Date.now();
      const meta: WorkspaceFile = {
        id: crypto.randomUUID(),
        name,
        mime: blob.type || "application/octet-stream",
        size: blob.size,
        kind: detectFileKind(name, blob.type),
        version: 1,
        createdAt: now,
        updatedAt: now,
      };
      const record: OperationRecord = {
        id: crypto.randomUUID(),
        fileId: meta.id,
        actor,
        operation: "convert",
        summary,
        fromVersion: 0,
        toVersion: 1,
        timestamp: now,
      };
      await saveFile(meta, blob);
      await saveHistory(record);
      setFiles((current) => [...current.filter((file) => !file.demo), meta]);
      setHistory((current) => [record, ...current]);
      setActiveId(meta.id);
      setInspection({
        title: "Derived file ready",
        facts: [
          { label: "Type", value: meta.kind.toUpperCase() },
          { label: "Version", value: "v1" },
          { label: "Bytes", value: meta.size.toLocaleString() },
        ],
        warnings: [],
        preview: `${summary} Select Inspect to parse the derived file locally.`,
      });
      setNotice(summary);
      return meta;
    },
    [],
  );

  const inspectTarget = useCallback(async (target: WorkspaceFile) => {
    const blob = target.demo ? undefined : await getFileBlob(target.id, target.version);
    return target.demo ? demoInspection[target.kind] : inspectBlob(target, blob);
  }, []);

  const inspectActive = useCallback(
    async (actor: OperationRecord["actor"] = "human", fileId?: string) => {
      const target = resolveFile(fileId);
      setBusy(true);
      try {
        const result = await inspectTarget(target);
        setInspection(result);
        if (fileId) setActiveId(target.id);
        await recordOperation("inspect", `Inspected ${target.name}`, actor, undefined, undefined, undefined, target);
        return result;
      } finally {
        setBusy(false);
      }
    },
    [inspectTarget, recordOperation, resolveFile],
  );

  const validateTarget = useCallback(async (target: WorkspaceFile, actor: OperationRecord["actor"] = "human") => {
    const result = await inspectTarget(target);
    setInspection(result);
    await recordOperation(
      "validate",
      result.warnings.length
        ? `Validation passed with ${result.warnings.length} compatibility warning${result.warnings.length > 1 ? "s" : ""}`
        : "Validation passed",
      actor,
      undefined,
      undefined,
      undefined,
      target,
    );
    return {
      passed: true,
      status: result.warnings.length ? "valid_with_warnings" : "valid",
      facts: result.facts,
      warnings: result.warnings,
    };
  }, [inspectTarget, recordOperation]);

  const extractActive = useCallback(
    async (limit = 20, actor: OperationRecord["actor"] = "human", fileId?: string) => {
      const target = resolveFile(fileId);
      const blob = target.demo ? undefined : await getFileBlob(target.id, target.version);
      if (!blob) {
        const result = demoInspection[target.kind];
        await recordOperation("extract", `Extracted demo content from ${target.name}`, actor, undefined, undefined, undefined, target);
        return { kind: target.kind, summary: result.title, text: result.preview, warnings: result.warnings };
      }
      const result = await extractContent(target, blob, limit);
      const facts = result.document
        ? [
            { label: "Paragraphs", value: String(result.document.paragraphs.length) },
            { label: "Headings", value: String(result.document.headings.length) },
            { label: "Tables", value: String(result.document.tables.length) },
            { label: "Images", value: String(result.document.images) },
          ]
        : result.pdf
          ? [
              { label: "Pages", value: String(result.pdf.pages.length) },
              { label: "Forms", value: result.pdf.hasForm ? "Present" : "None" },
            ]
          : result.columns
            ? [
                { label: "Rows", value: String(result.rows?.length ?? 0) },
                { label: "Columns", value: String(result.columns.length) },
              ]
            : [{ label: "Characters", value: String(result.text?.length ?? 0) }];
      setInspection({
        title: "Content extraction",
        facts,
        warnings: result.warnings,
        preview: result.text ?? JSON.stringify(result.rows?.slice(0, 12) ?? [], null, 2),
      });
      if (fileId) setActiveId(target.id);
      await recordOperation("extract", result.summary, actor, undefined, undefined, undefined, target);
      return result;
    },
    [recordOperation, resolveFile],
  );

  const loadDataSources = useCallback(async (query: DataQuery): Promise<DataFrameSource[]> => {
    const sourceIds = [...new Set([
      ...(query.joins ?? []).map((join) => join.fileId),
      ...(query.unions ?? []).map((union) => union.fileId),
    ])];
    const sources: DataFrameSource[] = [];
    for (const fileId of sourceIds) {
      const file = files.find((item) => item.id === fileId);
      if (!file || file.kind !== "table" || file.demo) throw new Error(`File ${fileId} is not an imported dataset.`);
      const blob = await getFileBlob(file.id, file.version);
      if (!blob) throw new Error(`Dataset ${file.name} has no local binary.`);
      sources.push({ file, blob });
    }
    return sources;
  }, [files]);

  const analyzeActive = useCallback(
    async (
      mode: "sample" | "profile" | "query",
      query: DataQuery = {},
      actor: OperationRecord["actor"] = "agent",
      fileId?: string,
    ) => {
      const target = resolveFile(fileId);
      if (target.kind !== "table") throw new Error("Select a dataset before running DataFrame analysis.");
      if (target.demo) {
        const result = demoInspection.table;
        await recordOperation("data_analysis", `Ran a demo ${mode} analysis`, actor, undefined, undefined, undefined, target);
        return { engine: "demo", mode, summary: result.title, preview: result.preview, warnings: result.warnings };
      }
      const source = await getFileBlob(target.id, target.version);
      if (!source) throw new Error("The selected dataset version has no local binary.");
      const result = await analyzeDataFrame(target, source, mode, query, await loadDataSources(query));
      setInspection({
        title: mode === "profile" ? "DataFrame profile" : "DataFrame result",
        facts: [
          { label: "Engine", value: result.engine },
          { label: "Source rows", value: result.rowCount.toLocaleString() },
          { label: "Result rows", value: result.rows.length.toLocaleString() },
          { label: "Columns", value: result.columns.length.toLocaleString() },
        ],
        warnings: [],
        preview: JSON.stringify(result.profile ?? result.rows.slice(0, 20), null, 2),
      });
      if (fileId) setActiveId(target.id);
      await recordOperation("data_analysis", result.summary, actor, undefined, undefined, undefined, target);
      return result;
    },
    [loadDataSources, recordOperation, resolveFile],
  );

  const formatActive = useCallback(
    async (request: DocumentPreset | DocumentFormatOptions = "research", actor: OperationRecord["actor"] = "human", fileId?: string, validate = false) => {
      const target = resolveFile(fileId);
      if (target.kind !== "docx") throw new Error("Select a DOCX before formatting a document.");
      const preset = typeof request === "string" ? request : request.preset ?? "research";
      if (target.demo) {
        await recordOperation("format", `Applied the ${preset} document preset`, actor, undefined, undefined, undefined, target);
        return { preset, options: typeof request === "string" ? undefined : request, demo: true };
      }
      const source = await getFileBlob(target.id, target.version);
      if (!source) throw new Error("The selected DOCX version has no local binary.");
      const output = await formatDocx(source, request);
      const updated = await recordOperation("format", `Applied ${preset} semantic document formatting`, actor, output, undefined, undefined, target);
      const validation = validate && updated ? await validateTarget(updated, actor) : undefined;
      if (fileId) setActiveId(target.id);
      return {
        artifact: updated ? { id: updated.id, name: updated.name, version: updated.version, bytes: updated.size } : null,
        operation: "format_document",
        preset,
        validation,
        next: validate ? ["render_preview"] : ["render_preview", "validate_file"],
      };
    },
    [recordOperation, resolveFile, validateTarget],
  );

  const convertActive = useCallback(
    async (format: string, options: { pages?: number[]; fileIds?: string[]; data?: DataQuery; validate?: boolean; outputName?: string } = {}, actor: OperationRecord["actor"] = "human", fileId?: string) => {
      const target = resolveFile(fileId);
      if (target.demo) throw new Error("Add a local file before creating a converted output.");
      const source = await getFileBlob(target.id, target.version);
      if (!source) throw new Error("The selected version has no local binary.");
      let output: Blob;
      if (target.kind === "docx" && format === "pdf") output = await convertDocxToPdf(source);
      else if (target.kind === "docx" && format === "docx" && options.fileIds?.length) {
        const additions: Blob[] = [];
        for (const fileId of options.fileIds) {
          const file = files.find((item) => item.id === fileId);
          if (!file || file.kind !== "docx" || file.demo) throw new Error(`File ${fileId} is not an imported DOCX.`);
          const blob = await getFileBlob(file.id, file.version);
          if (!blob) throw new Error(`DOCX ${file.name} has no local binary.`);
          additions.push(blob);
        }
        output = await mergeDocx([source, ...additions]);
      }
      else if (target.kind === "docx" && (format === "html" || format === "markdown" || format === "text")) output = await convertDocx(source, format);
      else if (target.kind === "pdf" && format === "pdf" && options.fileIds?.length) {
        const additions: Blob[] = [];
        for (const fileId of options.fileIds) {
          const file = files.find((item) => item.id === fileId);
          if (!file || file.kind !== "pdf" || file.demo) throw new Error(`File ${fileId} is not an imported PDF.`);
          const blob = await getFileBlob(file.id, file.version);
          if (!blob) throw new Error(`PDF ${file.name} has no local binary.`);
          additions.push(blob);
        }
        output = await mergePdfs([source, ...additions]);
      }
      else if (target.kind === "pdf" && format === "pdf") output = await extractPdfPages(source, options.pages);
      else if (target.kind === "table" && ["csv", "json", "jsonl", "xlsx", "parquet"].includes(format)) {
        const query = options.data ?? {};
        output = await convertDataFrame(target, source, format as "csv" | "json" | "jsonl" | "xlsx" | "parquet", query, await loadDataSources(query));
      }
      else if (target.kind === "image" && format === "webp") output = await transformImage(source);
      else if (target.kind === "text" && format === "docx") output = await convertTextToDocx(source, target.name);
      else if (target.kind === "text" && format === "html") output = await transformText(source, "markdown-to-html");
      else if (target.kind === "text" && format === "markdown") output = await transformText(source, "html-to-markdown");
      else if (target.kind === "text" && format === "json") output = await transformText(source, "format-json");
      else throw new Error(`Conversion from ${target.kind.toUpperCase()} to ${format.toUpperCase()} is not supported.`);
      const extension = format === "markdown" ? "md" : format === "text" ? "txt" : format;
      const name = options.outputName?.trim() || (target.kind === "pdf" && format === "pdf"
        ? `${target.name.replace(/\.pdf$/i, "")}-${options.fileIds?.length ? "merged" : "pages"}.pdf`
        : target.kind === "docx" && format === "docx"
          ? `${target.name.replace(/\.docx$/i, "")}-merged.docx`
        : replaceExtension(target.name, extension));
      const derived = await createDerivedFile(output, name, `Created ${name} from ${target.name}`, actor);
      const validation = options.validate ? await validateTarget(derived, actor) : undefined;
      return {
        artifact: { id: derived.id, name: derived.name, kind: derived.kind, version: derived.version, bytes: derived.size },
        operation: "convert_file",
        validation,
        next: options.validate ? ["render_preview"] : ["inspect_file", "validate_file"],
      };
    },
    [createDerivedFile, files, loadDataSources, resolveFile, validateTarget],
  );

  const exportActive = useCallback(
    async (actor: OperationRecord["actor"] = "human") => {
      if (!activeFile) throw new Error("No file is selected.");
      const blob = activeFile.demo
        ? new Blob(
            [
              `Agent File Workbench demo export\n${activeFile.name}\n${inspection.preview ?? ""}`,
            ],
            { type: "text/plain" },
          )
        : await getFileBlob(activeFile.id, activeFile.version);
      if (!blob) throw new Error("The selected version has no local binary.");
      downloadBlob(
        blob,
        activeFile.demo ? `${activeFile.name}.preview.txt` : activeFile.name,
      );
      await recordOperation("export", `Exported ${activeFile.name}`, actor);
      return { name: activeFile.name, bytes: blob.size };
    },
    [activeFile, inspection, recordOperation],
  );

  const transformActive = useCallback(
    async (actor: OperationRecord["actor"] = "human") => {
      if (!activeFile) throw new Error("No file is selected.");
      setBusy(true);
      const source = activeFile.demo
        ? undefined
        : await getFileBlob(activeFile.id, activeFile.version);
      let output = source;
      let changes: Partial<WorkspaceFile> | undefined;
      let summary = `Applied ${activeFile.kind} operation`;
      if (source && activeFile.kind === "image") {
        output = await transformImage(source);
        changes = {
          name: replaceExtension(activeFile.name, "webp"),
          mime: "image/webp",
        };
        summary = "Resized and compressed image to WebP";
      }
      if (source && activeFile.kind === "docx") {
        output = await formatDocx(source);
        summary = "Rebuilt the DOCX with the research report preset";
      }
      if (source && activeFile.kind === "pdf") {
        output = await organizePdf(source);
        summary = "Rotated the first PDF page";
      }
      if (source && activeFile.kind === "text") {
        const mode = activeFile.name.endsWith(".json")
          ? "format-json"
          : activeFile.name.endsWith(".html")
            ? "html-to-markdown"
            : "markdown-to-html";
        output = await transformText(source, mode);
        changes =
          mode === "markdown-to-html"
            ? {
                name: replaceExtension(activeFile.name, "html"),
                mime: "text/html",
              }
            : mode === "html-to-markdown"
              ? {
                  name: replaceExtension(activeFile.name, "md"),
                  mime: "text/markdown",
                }
              : { mime: "application/json" };
        summary = `Converted text with ${mode}`;
      }
      if (activeFile.kind === "docx" && !source)
        summary = "Applied the research document preset";
      if (activeFile.kind === "table")
        summary = "Materialized a local data preview";
      if (activeFile.kind === "pptx")
        summary = "Extracted presentation structure (read-only)";
      if (activeFile.kind === "media")
        summary = "Probed media metadata (read-only)";
      await recordOperation(
        activeFile.kind === "pdf" ? "organize" : "transform",
        summary,
        actor,
        output,
        changes,
      );
      setBusy(false);
      return { summary, outputBytes: output?.size ?? activeFile.size };
    },
    [activeFile, recordOperation],
  );

  const patchActive = useCallback(
    async (patch: DocumentPatch, actor: OperationRecord["actor"] = "agent", fileId?: string, validate = false) => {
      const target = resolveFile(fileId);
      if (!["docx", "pdf", "table"].includes(target.kind))
        throw new Error("Select a DOCX, PDF, or XLSX before patching structured content.");
      if (target.demo) {
        await recordOperation(
          "document_patch",
          `Applied ${patch.action} to the demo ${target.kind.toUpperCase()}`,
          actor,
          undefined,
          undefined,
          undefined,
          target,
        );
        return { changes: 1, demo: true };
      }
      const source = await getFileBlob(target.id, target.version);
      if (!source) throw new Error("The selected document version has no local binary.");
      const result = target.kind === "docx"
        ? await patchDocx(source, patch)
        : target.kind === "pdf"
          ? await patchPdf(source, patch)
          : await patchSpreadsheet(source, target.name, patch);
      const summary = `${patch.action.replaceAll("_", " ")} updated ${result.changes} item${result.changes === 1 ? "" : "s"}`;
      const updated = await recordOperation(
        "document_patch",
        summary,
        actor,
        result.blob,
        undefined,
        result.warnings,
        target,
      );
      const validation = validate && updated ? await validateTarget(updated, actor) : undefined;
      if (fileId) setActiveId(target.id);
      return {
        artifact: updated ? { id: updated.id, name: updated.name, version: updated.version, bytes: updated.size } : null,
        operation: patch.action,
        changes: result.changes,
        warnings: result.warnings,
        validation,
        next: validate ? ["render_preview"] : ["render_preview", "validate_file"],
      };
    },
    [recordOperation, resolveFile, validateTarget],
  );

  const validateActive = useCallback(
    async (actor: OperationRecord["actor"] = "human", fileId?: string) => {
      const target = resolveFile(fileId);
      if (fileId) setActiveId(target.id);
      return validateTarget(target, actor);
    },
    [resolveFile, validateTarget],
  );

  const undo = useCallback(
    async (actor: OperationRecord["actor"] = "human") => {
      if (!activeFile || activeFile.version <= 1)
        throw new Error("There is no earlier version to restore.");
      const previousVersion = activeFile.version - 1;
      const previousBlob = activeFile.demo
        ? undefined
        : await getFileBlob(activeFile.id, previousVersion);
      const previousMime = previousBlob?.type || activeFile.mime;
      const next = {
        ...activeFile,
        name: nameForMime(activeFile.name, previousMime),
        mime: previousMime,
        version: previousVersion,
        size: previousBlob?.size ?? activeFile.size,
        updatedAt: Date.now(),
      };
      if (!activeFile.demo) await saveFile(next);
      const record: OperationRecord = {
        id: crypto.randomUUID(),
        fileId: activeFile.id,
        actor,
        operation: "workspace_undo",
        summary: `Restored ${activeFile.name} to v${previousVersion}`,
        fromVersion: activeFile.version,
        toVersion: previousVersion,
        timestamp: Date.now(),
      };
      if (!activeFile.demo) await saveHistory(record);
      setFiles((current) =>
        current.map((file) => (file.id === activeFile.id ? next : file)),
      );
      setHistory((current) => [record, ...current]);
      setNotice(record.summary);
      return next;
    },
    [activeFile],
  );

  const clearWorkspace = useCallback(async () => {
    const clearedFiles = files.length;
    const clearedHistory = history.length;
    await resetWorkspace();
    setFiles([]);
    setActiveId("");
    setHistory([]);
    setInspection(emptyInspection);
    if (inputRef.current) inputRef.current.value = "";
    setNotice("Workspace cleared");
    return { clearedFiles, clearedHistory, selectedFileId: null };
  }, [files.length, history.length]);

  const loadSample = useCallback(async () => {
    await resetWorkspace();
    if (inputRef.current) inputRef.current.value = "";
    setWorkspace("research");
    setFiles(demoFiles);
    setActiveId("brief");
    setHistory(demoHistory);
    setInspection(demoInspection.docx);
    setNotice("Sample workspace loaded");
  }, []);

  const switchWorkspace = useCallback(() => {
    const next = workspace === "research" ? "operations" : "research";
    const nextFiles = next === "research" ? demoFiles : operationsFiles;
    setWorkspace(next);
    setFiles(nextFiles);
    setActiveId(nextFiles[0].id);
    setHistory(next === "research" ? demoHistory : operationsHistory);
    setInspection(demoInspection.docx);
    setNotice(`${next === "research" ? "Research Report" : "Operations Pack"} workspace selected`);
  }, [workspace]);

  const selectFile = useCallback(
    (fileId: string) => {
      const next = files.find((file) => file.id === fileId);
      if (!next)
        throw new Error(`File ${fileId} does not exist in this workspace.`);
      setActiveId(fileId);
      setInspection(
        next.demo
          ? demoInspection[next.kind]
          : {
              title: "Ready to inspect",
              facts: [
                { label: "Type", value: next.kind.toUpperCase() },
                { label: "Version", value: `v${next.version}` },
              ],
              warnings: [],
              preview: "Choose Inspect to parse this file locally.",
            },
      );
      setMobileFiles(false);
      setNotice(`${next.name} selected`);
      return next;
    },
    [files],
  );

  const renameFile = useCallback(
    async (fileId: string | undefined, name: string, actor: OperationRecord["actor"] = "agent") => {
      const target = resolveFile(fileId);
      if (!name.trim()) throw new Error("name is required when renaming a file.");
      const changes = { name: name.trim(), kind: detectFileKind(name.trim(), target.mime), mime: mimeForFileName(name.trim(), target.mime) };
      const updated = await recordOperation("rename", `Renamed ${target.name} to ${changes.name}`, actor, undefined, changes, undefined, target);
      if (updated) setActiveId(updated.id);
      return updated;
    },
    [recordOperation, resolveFile],
  );

  const createWorkbook = useCallback(
    async (spec: SpreadsheetWorkbookSpec, actor: OperationRecord["actor"] = "agent", validate = false) => {
      const result = await createSpreadsheetWorkbook(spec);
      const derived = await createDerivedFile(result.blob, result.name, `Created ${result.name} with ${spec.sheets.length} worksheets`, actor);
      const validation = validate ? await validateTarget(derived, actor) : undefined;
      return {
        artifact: { id: derived.id, name: derived.name, kind: derived.kind, version: derived.version, bytes: derived.size },
        operation: "create_workbook",
        changes: result.changes,
        warnings: result.warnings,
        validation,
        next: validate ? ["render_preview"] : ["inspect_file", "validate_file"],
      };
    },
    [createDerivedFile, validateTarget],
  );

  const tools = useMemo<ToolDefinition[]>(() => {
    const empty = {
      type: "object",
      properties: {},
      additionalProperties: false,
    };
    const fileTarget = {
      type: "object",
      properties: {
        fileId: { type: "string", description: "Optional file ID from workspace_file(list); omitted uses the selected file." },
      },
      additionalProperties: false,
    };
    const dataQuerySchema = {
      type: "object",
      description: "Declarative DataFrame pipeline. Omit fields you do not need.",
      properties: {
        sheet: { type: "string", description: "Optional XLSX worksheet name for the selected dataset." },
        joins: {
          type: "array",
          description: "Join other imported datasets by file ID. Use base.column and alias.column in select/filter/groupBy when needed.",
          items: {
            type: "object",
            properties: {
              fileId: { type: "string", description: "Dataset ID returned by workspace_file(list)." },
              alias: { type: "string", description: "Optional source alias; defaults to joined_1, joined_2, and so on." },
              sheet: { type: "string", description: "Optional XLSX worksheet name for this source." },
              type: { type: "string", enum: ["inner", "left", "right", "full"] },
              leftColumn: { type: "string", description: "Column in the selected base dataset." },
              rightColumn: { type: "string", description: "Column in the joined dataset." },
            },
            required: ["fileId", "leftColumn", "rightColumn"],
            additionalProperties: false,
          },
        },
        unions: {
          type: "array",
          description: "Append rows from compatible imported datasets by column name.",
          items: {
            type: "object",
            properties: {
              fileId: { type: "string", description: "Dataset ID returned by workspace_file(list)." },
              sheet: { type: "string", description: "Optional XLSX worksheet name for this source." },
            },
            required: ["fileId"],
            additionalProperties: false,
          },
        },
        select: { type: "array", items: { type: "string" }, description: "Columns to project; qualified aliases are supported for joins." },
        filters: {
          type: "array",
          items: {
            type: "object",
            properties: {
              column: { type: "string" },
              operator: { type: "string", enum: ["eq", "neq", "gt", "gte", "lt", "lte", "contains", "starts_with", "ends_with", "in", "is_null", "not_null"] },
              value: { description: "Scalar value, or an array for the in operator." },
            },
            required: ["column", "operator"],
            additionalProperties: false,
          },
        },
        groupBy: { type: "array", items: { type: "string" }, description: "Grouping columns." },
        aggregations: {
          type: "array",
          items: {
            type: "object",
            properties: {
              operation: { type: "string", enum: ["count", "sum", "mean", "min", "max", "median", "nunique"] },
              column: { type: "string", description: "Omit only for count(*)." },
              as: { type: "string", description: "Optional output column name." },
            },
            required: ["operation"],
            additionalProperties: false,
          },
        },
        sort: {
          type: "array",
          items: {
            type: "object",
            properties: { column: { type: "string" }, direction: { type: "string", enum: ["asc", "desc"] } },
            required: ["column"],
            additionalProperties: false,
          },
        },
        offset: { type: "integer", minimum: 0 },
        limit: { type: "integer", minimum: 0 },
      },
      additionalProperties: false,
    };
    const spreadsheetStyleSchema = {
      type: "object",
      properties: {
        bold: { type: "boolean" },
        italic: { type: "boolean" },
        fontColor: { type: "string", description: "Hex RGB/ARGB color, e.g. #17365D." },
        fillColor: { type: "string", description: "Solid fill hex RGB/ARGB color." },
        numberFormat: { type: "string", description: "Excel number format, e.g. $#,##0.00 or 0.0%." },
        horizontal: { type: "string", enum: ["left", "center", "right"] },
        vertical: { type: "string", enum: ["top", "middle", "bottom"] },
        wrapText: { type: "boolean" },
      },
      additionalProperties: false,
    };
    const spreadsheetCellSchema = {
      type: "object",
      properties: {
        address: { type: "string", description: "A1 cell address." },
        value: { anyOf: [{ type: "string" }, { type: "number" }, { type: "boolean" }, { type: "null" }] },
        formula: { type: "string", description: "Excel formula without or with a leading equals sign." },
        result: { anyOf: [{ type: "string" }, { type: "number" }, { type: "boolean" }, { type: "null" }], description: "Optional cached/displayed formula result." },
        style: spreadsheetStyleSchema,
      },
      required: ["address"],
      additionalProperties: false,
    };
    const spreadsheetSheetSchema = {
      type: "object",
      properties: {
        name: { type: "string" },
        title: { type: "string", description: "Optional styled title row." },
        headers: { type: "array", items: { type: "string" }, description: "Header labels written on headerRow." },
        rows: { type: "array", items: { type: "array", items: { anyOf: [{ type: "string" }, { type: "number" }, { type: "boolean" }, { type: "null" }] } } },
        cells: { type: "array", items: spreadsheetCellSchema },
        titleRow: { type: "integer", minimum: 1 },
        headerRow: { type: "integer", minimum: 1 },
        freezeRows: { type: "integer", minimum: 0 },
        freezeColumns: { type: "integer", minimum: 0 },
        columnWidths: { type: "object", additionalProperties: { type: "number", minimum: 1 } },
        currencyColumns: { type: "array", items: { type: "string" } },
        percentageColumns: { type: "array", items: { type: "string" } },
        statusColumn: { type: "string" },
        statusStyles: { type: "object", additionalProperties: spreadsheetStyleSchema },
      },
      required: ["name"],
      additionalProperties: false,
    };
    return [
      {
        name: "workspace_file",
        description:
          "List, select, inspect history, undo, or discover file-specific capabilities in the browser-local workspace. Use list before select and capabilities before complex work.",
        schema: {
          type: "object",
          properties: {
            action: { type: "string", enum: ["list", "select", "history", "undo", "rename", "capabilities", "clear"] },
            fileId: { type: "string", description: "File ID returned by action=list; required for select and optional for history or capabilities." },
            name: { type: "string", description: "New file name for action=rename." },
            category: { type: "string", description: "Optional capability category returned by a previous capabilities call." },
          },
          required: ["action"],
          additionalProperties: false,
        },
        execute: async ({ action, fileId, name, category }) => {
          if (action === "list") return files.map(({ id, name, kind, size, version }) => ({ id, name, kind, size, version }));
          if (action === "clear") return clearWorkspace();
          if (action === "select") {
            if (!fileId) throw new Error("fileId is required when action is select.");
            return selectFile(String(fileId));
          }
          if (action === "history") return history.filter((item) => item.fileId === (fileId ?? activeFile?.id));
          if (action === "undo") return undo("agent");
          if (action === "rename") return renameFile(fileId == null ? undefined : String(fileId), String(name ?? ""));
          if (action === "capabilities") return fileCapabilities(fileId ? resolveFile(String(fileId)).kind : activeFile?.kind, category == null ? undefined : String(category));
          throw new Error(`Unknown workspace action: ${String(action)}`);
        },
      },
      {
        name: "inspect_file",
        description:
          "Inspect a file locally by fileId, or use the selected file when omitted. Returns structural facts, a safe text preview, and compatibility warnings.",
        readOnly: true,
        schema: fileTarget,
        execute: async ({ fileId }) => inspectActive("agent", fileId == null ? undefined : String(fileId)),
      },
      {
        name: "extract_content",
        description: "Extract semantic content by fileId, or run a local DuckDB DataFrame sample/profile/query without creating a new version.",
        readOnly: true,
        schema: {
          type: "object",
          properties: {
            fileId: fileTarget.properties.fileId,
            limit: { type: "integer", minimum: 1, maximum: 100, description: "Maximum semantic rows, pages, or slides; defaults to 20." },
            mode: { type: "string", enum: ["semantic", "sample", "profile", "query"], description: "DataFrame modes apply only to table files." },
            data: dataQuerySchema,
          },
          additionalProperties: false,
        },
        execute: async ({ fileId, limit, mode, data }) => {
          const requestedMode = mode == null ? "semantic" : String(mode);
          const targetId = fileId == null ? undefined : String(fileId);
          if (requestedMode === "semantic") return extractActive(limit == null ? 20 : Number(limit), "agent", targetId);
          return analyzeActive(requestedMode as "sample" | "profile" | "query", parseDataQuery(data), "agent", targetId);
        },
      },
      {
        name: "patch_document",
        description: "Patch DOCX, PDF, or XLSX content as a new version using format-aware libraries. Pass fileId directly, batch related edits, and use validate:true when verification is required.",
        schema: {
          type: "object",
          properties: {
            fileId: fileTarget.properties.fileId,
            action: { type: "string", enum: ["replace", "redact", "fill_template", "set_table_cell", "set_table_cells", "append", "prepend", "insert_paragraphs", "delete_paragraphs", "set_paragraph_style", "remove_comments", "set_properties", "rotate_pages", "delete_pages", "reorder_pages", "watermark", "fill_form", "set_cells", "create_workbook"] },
            find: { type: "string", minLength: 1, description: "Exact text for replace or redact." },
            replacement: { type: "string", description: "Replacement text for replace." },
            text: { type: "string", description: "Text for append, prepend, watermark, or DOCX table cell content." },
            scope: {
              type: "object",
              description: "Optional DOCX replace/fill scope; choose a heading or 1-based paragraph.",
              properties: { heading: { type: "string" }, paragraph: { type: "integer", minimum: 1 } },
              additionalProperties: false,
            },
            paragraph: { type: "integer", minimum: 1, description: "1-based DOCX paragraph target for structural operations." },
            anchor: { type: "string", description: "Exact DOCX paragraph text used as a structural anchor." },
            position: { type: "string", enum: ["before", "after"], description: "Insert relative to paragraph or anchor; defaults to after." },
            style: { type: "string", description: "Word paragraph style ID, e.g. Heading1 or Normal." },
            paragraphs: {
              type: "array",
              description: "Batch structural DOCX paragraph insertions. Each item needs text and paragraph or anchor.",
              items: {
                type: "object",
                properties: {
                  text: { type: "string" },
                  style: { type: "string" },
                  paragraph: { type: "integer", minimum: 1 },
                  anchor: { type: "string" },
                  position: { type: "string", enum: ["before", "after"] },
                },
                required: ["text"],
                additionalProperties: false,
              },
            },
            paragraphTargets: {
              type: "array",
              description: "DOCX paragraph targets for deletion or style updates; use paragraph index or exact anchor text.",
              items: {
                type: "object",
                properties: { paragraph: { type: "integer", minimum: 1 }, anchor: { type: "string" } },
                additionalProperties: false,
              },
            },
            table: { type: "integer", minimum: 1, description: "1-based DOCX table number." },
            row: { type: "integer", minimum: 1, description: "1-based DOCX table row." },
            column: { type: "integer", minimum: 1, description: "1-based DOCX table column." },
            tableCells: {
              type: "array",
              description: "Batch DOCX table updates. May accompany fill_template so placeholders and cells update in one version.",
              items: {
                type: "object",
                properties: {
                  table: { type: "integer", minimum: 1 },
                  row: { type: "integer", minimum: 1 },
                  column: { type: "integer", minimum: 1 },
                  text: { type: "string" },
                },
                required: ["table", "row", "column", "text"],
                additionalProperties: false,
              },
            },
            pages: { type: "array", items: { type: "integer", minimum: 1 }, description: "Optional 1-based PDF pages; omitted means all pages." },
            order: { type: "array", items: { type: "integer", minimum: 1 }, description: "Complete 1-based page order for reorder_pages." },
            degrees: { type: "integer", enum: [90, 180, 270, -90] },
            opacity: { type: "number", minimum: 0.05, maximum: 1 },
            title: { type: "string" },
            subject: { type: "string" },
            author: { type: "string", description: "PDF author metadata for set_properties." },
            keywords: { type: "string", description: "Comma-separated keywords." },
            values: { type: "object", additionalProperties: { type: "string" }, description: "For fill_template, maps placeholder names to replacement text; e.g. { client: 'Acme' } fills {{client}}." },
            formValues: {
              type: "object",
              description: "For fill_form, maps PDF field names to text, boolean, or string-array values.",
              additionalProperties: { anyOf: [{ type: "string" }, { type: "boolean" }, { type: "array", items: { type: "string" } }] },
            },
            flatten: { type: "boolean", description: "Flatten PDF form fields after filling." },
            validate: { type: "boolean", description: "Validate the new version in the same call and return structural facts and warnings." },
            sheet: { type: "string", description: "Optional XLSX worksheet name for set_cells." },
            cells: {
              type: "array",
              description: "XLSX cell updates. Each item sets a value or formula in an A1 address.",
              items: {
                type: "object",
                properties: {
                  address: { type: "string" },
                  value: { anyOf: [{ type: "string" }, { type: "number" }, { type: "boolean" }, { type: "null" }] },
                  formula: { type: "string" },
                  result: { anyOf: [{ type: "string" }, { type: "number" }, { type: "boolean" }, { type: "null" }] },
                  style: spreadsheetStyleSchema,
                },
                required: ["address"],
                additionalProperties: false,
              },
            },
            sheetAction: { type: "string", enum: ["create", "rename", "delete", "configure"], description: "XLSX worksheet lifecycle action." },
            newSheetName: { type: "string", description: "New worksheet name for sheetAction=create or rename." },
            freezeRows: { type: "integer", minimum: 0, description: "Number of top worksheet rows to freeze." },
            freezeColumns: { type: "integer", minimum: 0, description: "Number of left worksheet columns to freeze." },
            columnWidths: { type: "object", additionalProperties: { type: "number", minimum: 1 }, description: "XLSX column widths keyed by A1 column letters or number." },
            workbook: {
              type: "object",
              description: "Create a presentation-ready XLSX workbook. Use action=create_workbook; rows/cells are explicit local values.",
              properties: {
                name: { type: "string" },
                sheets: { type: "array", minItems: 1, items: spreadsheetSheetSchema },
              },
              required: ["name", "sheets"],
              additionalProperties: false,
            },
          },
          required: ["action"],
          additionalProperties: false,
        },
        execute: async (args) => {
          if (args.action === "create_workbook") return createWorkbook(parseSpreadsheetWorkbook(args.workbook), "agent", Boolean(args.validate));
          return patchActive({
          action: String(args.action) as DocumentPatch["action"],
          find: args.find == null ? undefined : String(args.find),
          replacement: args.replacement == null ? undefined : String(args.replacement),
          text: args.text == null ? undefined : String(args.text),
          scope: args.scope && typeof args.scope === "object" && !Array.isArray(args.scope) ? {
            heading: (args.scope as Record<string, unknown>).heading == null ? undefined : String((args.scope as Record<string, unknown>).heading),
            paragraph: (args.scope as Record<string, unknown>).paragraph == null ? undefined : Number((args.scope as Record<string, unknown>).paragraph),
          } : undefined,
          paragraph: args.paragraph == null ? undefined : Number(args.paragraph),
          anchor: args.anchor == null ? undefined : String(args.anchor),
          position: args.position == null ? undefined : String(args.position) as DocumentPatch["position"],
          style: args.style == null ? undefined : String(args.style),
          paragraphs: Array.isArray(args.paragraphs) ? args.paragraphs.map((item) => {
            const entry = item as Record<string, unknown>;
            return {
              text: String(entry.text ?? ""),
              style: entry.style == null ? undefined : String(entry.style),
              paragraph: entry.paragraph == null ? undefined : Number(entry.paragraph),
              anchor: entry.anchor == null ? undefined : String(entry.anchor),
              position: entry.position == null ? undefined : String(entry.position) as "before" | "after",
            };
          }) : undefined,
          paragraphTargets: Array.isArray(args.paragraphTargets) ? args.paragraphTargets.map((item) => {
            const entry = item as Record<string, unknown>;
            return { paragraph: entry.paragraph == null ? undefined : Number(entry.paragraph), anchor: entry.anchor == null ? undefined : String(entry.anchor) };
          }) : undefined,
          table: args.table == null ? undefined : Number(args.table),
          row: args.row == null ? undefined : Number(args.row),
          column: args.column == null ? undefined : Number(args.column),
          tableCells: Array.isArray(args.tableCells) ? args.tableCells.map((item) => {
            const cell = item as Record<string, unknown>;
            return { table: Number(cell.table), row: Number(cell.row), column: Number(cell.column), text: String(cell.text) };
          }) : undefined,
          pages: Array.isArray(args.pages) ? args.pages.map(Number) : undefined,
          order: Array.isArray(args.order) ? args.order.map(Number) : undefined,
          degrees: args.degrees == null ? undefined : Number(args.degrees),
          opacity: args.opacity == null ? undefined : Number(args.opacity),
          title: args.title == null ? undefined : String(args.title),
          subject: args.subject == null ? undefined : String(args.subject),
          author: args.author == null ? undefined : String(args.author),
          keywords: args.keywords == null ? undefined : String(args.keywords),
          values: args.values && typeof args.values === "object" && !Array.isArray(args.values)
            ? Object.fromEntries(Object.entries(args.values as Record<string, unknown>).map(([key, value]) => [key, String(value)]))
            : undefined,
          formValues: args.formValues && typeof args.formValues === "object" && !Array.isArray(args.formValues)
            ? Object.fromEntries(Object.entries(args.formValues as Record<string, unknown>).map(([key, value]) => [key, Array.isArray(value) ? value.map(String) : typeof value === "boolean" ? value : String(value)]))
            : undefined,
          flatten: args.flatten == null ? undefined : Boolean(args.flatten),
          sheet: args.sheet == null ? undefined : String(args.sheet),
          cells: Array.isArray(args.cells) ? args.cells.map((item) => {
            const cell = item as Record<string, unknown>;
            return {
              address: String(cell.address),
              value: cell.value == null ? null : typeof cell.value === "number" || typeof cell.value === "boolean" ? cell.value : String(cell.value),
              formula: cell.formula == null ? undefined : String(cell.formula),
              result: cell.result === undefined ? undefined : typeof cell.result === "number" || typeof cell.result === "boolean" ? cell.result : cell.result === null ? null : String(cell.result),
              style: cell.style && typeof cell.style === "object" && !Array.isArray(cell.style) ? parseSpreadsheetCellStyle(cell.style as Record<string, unknown>) : undefined,
            };
          }) : undefined,
          sheetAction: args.sheetAction == null ? undefined : String(args.sheetAction) as DocumentPatch["sheetAction"],
          newSheetName: args.newSheetName == null ? undefined : String(args.newSheetName),
          freezeRows: args.freezeRows == null ? undefined : Number(args.freezeRows),
          freezeColumns: args.freezeColumns == null ? undefined : Number(args.freezeColumns),
          columnWidths: args.columnWidths && typeof args.columnWidths === "object" && !Array.isArray(args.columnWidths) ? Object.fromEntries(Object.entries(args.columnWidths as Record<string, unknown>).map(([key, value]) => [key, Number(value)])) : undefined,
          workbook: args.workbook as DocumentPatch["workbook"],
        }, "agent", args.fileId == null ? undefined : String(args.fileId), Boolean(args.validate));
        },
      },
      {
        name: "format_document",
        description: "Semantically rebuild the selected DOCX as a new version using docx + Mammoth. Choose a preset and optionally control page, margins, typography, spacing, alignment, headers, footers, and page numbers.",
        schema: {
          type: "object",
          properties: {
            fileId: fileTarget.properties.fileId,
            preset: { type: "string", enum: ["research", "academic", "business"] },
            pageSize: { type: "string", enum: ["A4", "letter"] },
            orientation: { type: "string", enum: ["portrait", "landscape"] },
            margins: {
              type: "object",
              description: "Margins in millimeters.",
              properties: {
                top: { type: "number", minimum: 0 }, right: { type: "number", minimum: 0 },
                bottom: { type: "number", minimum: 0 }, left: { type: "number", minimum: 0 },
              },
              additionalProperties: false,
            },
            bodyFont: { type: "string" },
            bodySize: { type: "number", minimum: 6, maximum: 72, description: "Points." },
            lineSpacing: { type: "number", minimum: 0.8, maximum: 4 },
            paragraphAfter: { type: "number", minimum: 0, maximum: 72, description: "Points after paragraphs." },
            alignment: { type: "string", enum: ["left", "center", "right", "justify"] },
            headerText: { type: "string" },
            footerText: { type: "string" },
            pageNumbers: { type: "boolean" },
            validate: { type: "boolean", description: "Validate the formatted version in the same call." },
          },
          additionalProperties: false,
        },
        execute: async (args) => formatActive(parseDocumentFormat(args), "agent", args.fileId == null ? undefined : String(args.fileId), Boolean(args.validate)),
      },
      {
        name: "convert_file",
        description: "Create a derived local file from fileId. For datasets, applies an optional declarative DataFrame pipeline and exports CSV, JSON, JSONL, XLSX, or Parquet without Python. Also supports document/PDF/image conversions and inline validation.",
        schema: {
          type: "object",
          properties: {
            fileId: fileTarget.properties.fileId,
            format: { type: "string", enum: ["pdf", "docx", "csv", "json", "jsonl", "xlsx", "parquet", "webp", "html", "markdown", "text"] },
            pages: { type: "array", items: { type: "integer", minimum: 1 }, description: "For PDF→PDF, optional 1-based pages to extract." },
            fileIds: { type: "array", items: { type: "string" }, description: "For PDF→PDF or DOCX→DOCX, file IDs to append in order." },
            outputName: { type: "string", description: "Optional exact name for the derived output (save-as)." },
            data: dataQuerySchema,
            validate: { type: "boolean", description: "Validate the derived artifact in the same call." },
          },
          required: ["format"],
          additionalProperties: false,
        },
        execute: async ({ fileId, format, pages, fileIds, data, validate, outputName }) => convertActive(String(format), {
          pages: Array.isArray(pages) ? pages.map(Number) : undefined,
          fileIds: Array.isArray(fileIds) ? fileIds.map(String) : undefined,
          data: parseDataQuery(data),
          validate: Boolean(validate),
          outputName: outputName == null ? undefined : String(outputName),
        }, "agent", fileId == null ? undefined : String(fileId)),
      },
      {
        name: "validate_file",
        description: "Validate a file's locally parsable structure by fileId, or use the selected file when omitted. Returns structural facts and explicit compatibility warnings.",
        readOnly: true,
        schema: fileTarget,
        execute: async ({ fileId }) => validateActive("agent", fileId == null ? undefined : String(fileId)),
      },
      {
        name: "render_preview",
        description:
          "Bring the selected file preview into view and return its current preview model.",
        readOnly: true,
        schema: empty,
        execute: async () => {
          document
            .querySelector(".preview-panel")
            ?.scrollIntoView({ behavior: "smooth", block: "start" });
          return {
            file: activeFile
              ? { id: activeFile.id, name: activeFile.name, kind: activeFile.kind, version: activeFile.version }
              : null,
            renderMode: activeFile?.demo
              ? "demo"
              : activeFile && ["docx", "pdf", "image", "media"].includes(activeFile.kind)
                ? "binary"
                : "semantic",
            inspection,
          };
        },
      },
    ];
  }, [
    activeFile,
    analyzeActive,
    convertActive,
    createWorkbook,
    extractActive,
    files,
    formatActive,
    history,
    inspectActive,
    inspection,
    patchActive,
    renameFile,
    resolveFile,
    clearWorkspace,
    selectFile,
    undo,
    validateActive,
  ]);

  const runQuickAction = async (label: string) => {
    try {
      if (label === "Query" && activeFile?.kind === "table") await analyzeActive("profile", { limit: 20 }, "human");
      else if (["Query", "Extract"].includes(label)) await extractActive();
      else if (["Inspect", "Probe"].includes(label)) await inspectActive();
      else if (label === "Validate") await validateActive();
      else if (label === "Export") await exportActive();
      else if (label === "Format") await formatActive();
      else await transformActive();
    } catch (error) {
      setBusy(false);
      setNotice(error instanceof Error ? error.message : String(error));
    }
  };

  const runDocumentPatch = async (patch: DocumentPatch) => {
    try {
      setBusy(true);
      await patchActive(patch, "human");
    } catch (error) {
      setNotice(error instanceof Error ? error.message : String(error));
    } finally {
      setBusy(false);
    }
  };

  const runDocumentConvert = async (format: string, pages?: number[]) => {
    try {
      setBusy(true);
      await convertActive(format, { pages }, "human");
    } catch (error) {
      setNotice(error instanceof Error ? error.message : String(error));
    } finally {
      setBusy(false);
    }
  };

  const runPdfMerge = async (fileIds: string[], outputName?: string) => {
    try {
      setBusy(true);
      await convertActive("pdf", { fileIds, outputName, validate: true }, "human");
    } catch (error) {
      setNotice(error instanceof Error ? error.message : String(error));
    } finally {
      setBusy(false);
    }
  };

  const runDocumentFormat = async (preset: DocumentPreset) => {
    try {
      setBusy(true);
      await formatActive(preset, "human");
    } catch (error) {
      setNotice(error instanceof Error ? error.message : String(error));
    } finally {
      setBusy(false);
    }
  };

  return (
    <main className="app-shell">
      <WebMCPTools tools={tools} />
      <header className="topbar">
        <div className="brand-lockup">
          <button
            className="icon-button mobile-menu"
            type="button"
            aria-label="Show files"
            onClick={() => setMobileFiles(true)}
          >
            <Menu size={18} />
          </button>
          <div className="brand-mark" aria-hidden="true">
            <Sparkles size={17} />
          </div>
          <div>
            <strong>Agent File Workbench</strong>
            <span>Local-first document operations</span>
          </div>
        </div>
        <div className="topbar-actions">
          <div className="privacy-pill">
            <LockKeyhole size={14} /> Files stay in this browser
          </div>
          <button
            className="status-pill"
            type="button"
            onClick={() =>
              setNotice(
                supportsWebMCP
                  ? `${tools.length} WebMCP tools registered`
                  : `${tools.length} tools ready; enable WebMCP in Chrome to expose them`,
              )
            }
          >
            <span className={supportsWebMCP ? "" : "standby"} />{" "}
            {supportsWebMCP ? "WebMCP ready" : "WebMCP standby"}{" "}
            <ChevronDown size={14} />
          </button>
          <button
            className="icon-button"
            type="button"
            aria-label="More options"
          >
            <MoreHorizontal size={18} />
          </button>
        </div>
      </header>

      <section className="context-bar" aria-label="Workspace controls">
        <div>
          <span className="eyebrow">WORKSPACE</span>
          <button className="workspace-name" type="button" onClick={switchWorkspace}>
            {isQuickWorkspace ? "Quick workspace" : workspace === "research" ? "Research Report" : "Operations Pack"}{" "}
            <ChevronDown size={14} />
          </button>
        </div>
        <div className="context-actions">
          <button
            className="secondary-button"
            type="button"
            onClick={() => clearWorkspace().catch((error) => setNotice(error instanceof Error ? error.message : String(error)))}
            disabled={busy || files.length === 0}
          >
            <Trash2 size={15} /> Clear workspace
          </button>
          <button
            className="secondary-button"
            type="button"
            onClick={loadSample}
            disabled={busy}
          >
            <RotateCcw size={15} /> Load sample workspace
          </button>
          <button
            className="primary-button"
            type="button"
            onClick={() => inputRef.current?.click()}
          >
            <Upload size={15} /> Add files
          </button>
          <input
            ref={inputRef}
            className="sr-only"
            aria-label="Add local files"
            type="file"
            accept={FILE_ACCEPT}
            multiple
            onChange={(event) => addFiles(event.target.files)}
          />
        </div>
      </section>

      <div className="workspace-grid">
        {mobileFiles && (
          <button
            className="drawer-backdrop"
            type="button"
            aria-label="Close files"
            onClick={() => setMobileFiles(false)}
          />
        )}
        <aside
          className={`file-panel panel ${mobileFiles ? "open" : ""}`}
          aria-label="Workspace files"
        >
          <div className="panel-heading">
            <div>
              <h2>Files</h2>
              <span>{files.length} items</span>
            </div>
            <div className="heading-actions">
              <button
                className="icon-button compact mobile-close"
                type="button"
                aria-label="Close files"
                onClick={() => setMobileFiles(false)}
              >
                <X size={16} />
              </button>
              <button
                className="icon-button compact"
                type="button"
                aria-label="Add a file"
                onClick={() => inputRef.current?.click()}
              >
                <Plus size={16} />
              </button>
            </div>
          </div>
          <button
            className="drop-zone"
            type="button"
            onClick={() => inputRef.current?.click()}
            onDragOver={(event) => event.preventDefault()}
            onDrop={(event) => {
              event.preventDefault();
              addFiles(event.dataTransfer.files);
            }}
          >
            <Upload size={16} />
            <span>Drop files or browse</span>
          </button>
          <div className="file-list">
            {files.map((file) => {
              const Icon = icons[file.kind];
              return (
                <button
                  className={`file-row ${activeId === file.id ? "active" : ""}`}
                  type="button"
                  key={file.id}
                  onClick={() => selectFile(file.id)}
                >
                  <span className={`file-icon ${file.kind}`}>
                    <Icon size={17} />
                  </span>
                  <span className="file-copy">
                    <strong>{file.name}</strong>
                    <small>
                      {formatBytes(file.size)} · v{file.version}
                    </small>
                  </span>
                  {activeId === file.id && (
                    <span className="active-dot" aria-label="Selected" />
                  )}
                </button>
              );
            })}
          </div>
          {!files.length ? <p className="empty-files">No task files yet. Drop one above to begin.</p> : null}
          <div className="local-note">
            <ShieldCheck size={15} />
            <span>
              <strong>Private by default</strong>IndexedDB stores versions
              locally.
            </span>
          </div>
        </aside>

        <section className="preview-panel panel" aria-label="File preview">
          <div className="preview-toolbar">
            <div className="preview-title">
              {activeFile &&
                (() => {
                  const Icon = icons[activeFile.kind];
                  return <Icon size={16} />;
                })()}
              <strong>{activeFile?.name ?? "No file selected"}</strong>
              <span>Saved locally</span>
            </div>
            <div className="preview-actions">
              <button
                className="toolbar-button"
                type="button"
                onClick={() => runQuickAction("Inspect")}
              >
                <ScanSearch size={15} /> Inspect
              </button>
              <button
                className="toolbar-button"
                type="button"
                onClick={() => runQuickAction("Export")}
              >
                <Download size={15} /> Export
              </button>
            </div>
          </div>
          <div className={`preview-stage kind-${activeFile?.kind ?? "docx"}`}>
            <Preview
              file={activeFile}
              inspection={inspection}
              workspace={workspace}
            />
          </div>
          <div className="preview-status">
            <span>
              <span className={`pulse-dot ${busy ? "busy" : ""}`} />{" "}
              {busy ? "Working locally…" : "Preview synced"}
            </span>
            <span>
              {activeFile ? `${activeFile.kind.toUpperCase()} · v${activeFile.version} · 100%` : "EMPTY WORKSPACE"}
            </span>
          </div>
        </section>

        <aside
          className={`inspector-panel panel ${detailsOpen ? "open" : ""}`}
          aria-label="Actions and history"
        >
          <button
            className="inspector-toggle"
            type="button"
            onClick={() => setDetailsOpen((value) => !value)}
          >
            <Bot size={16} /> {detailsOpen ? "Hide tools" : "Show tools"}
          </button>
          <div className="inspector-content">
            <div className="inspector-section">
              <div className="panel-heading small">
                <div>
                  <span className="eyebrow">ACTIVE FILE</span>
                  <h2>
                    {activeFile ? toolLabels[activeFile.kind] : "File tools"}
                  </h2>
                </div>
                <Bot size={18} />
              </div>
              {activeFile ? <>
              <div className="health-card">
                <span className="health-score">
                  {inspection.warnings.length ? "B" : "A"}
                </span>
                <div>
                  <strong>{inspection.title}</strong>
                  <small>
                    {inspection.warnings.length
                      ? `${inspection.warnings.length} warning${inspection.warnings.length > 1 ? "s" : ""}`
                      : "Ready for local operations"}
                  </small>
                </div>
                <span className="success-label">
                  {inspection.warnings.length ? "Review" : "High"}
                </span>
              </div>
              <div className="quick-grid">
                {(activeFile
                  ? actionSets[activeFile.kind]
                  : actionSets.docx
                ).map(([label, detail, Icon]) => (
                  <button
                    type="button"
                    key={label}
                    onClick={() => runQuickAction(label)}
                    disabled={busy}
                  >
                    <Icon size={16} />
                    <span>
                      <strong>{label}</strong>
                      <small>{detail}</small>
                    </span>
                  </button>
                ))}
              </div>
              {activeFile && (activeFile.kind === "docx" || activeFile.kind === "pdf") ? (
                <DocumentLab
                  kind={activeFile.kind}
                  busy={busy}
                  findText={findText}
                  replacementText={replacementText}
                  documentText={documentText}
                  pageText={pageText}
                  pageOrder={pageOrder}
                  onFindText={setFindText}
                  onReplacementText={setReplacementText}
                  onDocumentText={setDocumentText}
                  onPageText={setPageText}
                  onPageOrder={setPageOrder}
                  onPatch={runDocumentPatch}
                  onConvert={runDocumentConvert}
                  pdfMergeFiles={files.filter((file) => file.kind === "pdf" && file.id !== activeFile.id)}
                  onMerge={runPdfMerge}
                  onFormat={runDocumentFormat}
                />
              ) : null}
              <div className="inspection-facts">
                {inspection.facts.map((fact) => (
                  <div key={fact.label}>
                    <span>{fact.label}</span>
                    <strong>{fact.value}</strong>
                  </div>
                ))}
                {inspection.warnings.map((warning) => (
                  <p className="warning" key={warning}>
                    {warning}
                  </p>
                ))}
              </div>
              </> : <div className="empty-tool-state">
                <Sparkles size={18} />
                <strong>Tools appear when a file is added</strong>
                <small>Drop a DOCX, PDF, spreadsheet, text file, image, presentation, or media file to start a temporary task.</small>
              </div>}
            </div>
            <div className="inspector-section history-section">
              <div className="section-title">
                <span>
                  <History size={15} /> History
                </span>
                <button
                  type="button"
                  onClick={() =>
                    undo().catch((error) => setNotice(error.message))
                  }
                >
                  <Undo2 size={13} /> Undo
                </button>
              </div>
              <ol className="history-list">
                {history
                  .filter((item) => item.fileId === activeFile?.id)
                  .slice(0, 4)
                  .map((item) => (
                    <li key={item.id}>
                      <span
                        className={
                          item.actor === "agent"
                            ? "agent-avatar"
                            : item.actor === "human"
                              ? "human-avatar"
                              : "history-avatar"
                        }
                      >
                        {item.actor === "agent" ? (
                          <Bot size={13} />
                        ) : item.actor === "human" ? (
                          "Y"
                        ) : (
                          <Clock3 size={13} />
                        )}
                      </span>
                      <div>
                        <strong>{item.summary}</strong>
                        <small>
                          {item.actor === "human"
                            ? "You"
                            : item.actor[0].toUpperCase() +
                              item.actor.slice(1)}{" "}
                          · v{item.toVersion}
                        </small>
                      </div>
                    </li>
                  ))}
              </ol>
            </div>
            <div className="agent-card">
              <div>
                <span>
                  <Bot size={16} />
                </span>
                <strong>{tools.length} core tools available</strong>
              </div>
              <p>
                One stable WebMCP surface covers every file type. Unsupported
                operations fail explicitly instead of adding more schemas.
              </p>
              <button
                type="button"
                onClick={() =>
                  setNotice(tools.map((tool) => tool.name).join(" · "))
                }
              >
                View site tools
              </button>
            </div>
          </div>
        </aside>
      </div>

      {notice ? (
        <div className="toast" role="status" aria-live="polite">
          <span className={`pulse-dot ${busy ? "busy" : ""}`} />
          {notice}
        </div>
      ) : null}
    </main>
  );
}

function DocumentLab({
  kind,
  busy,
  findText,
  replacementText,
  documentText,
  pageText,
  pageOrder,
  onFindText,
  onReplacementText,
  onDocumentText,
  onPageText,
  onPageOrder,
  onPatch,
  onConvert,
  pdfMergeFiles,
  onMerge,
  onFormat,
}: {
  kind: "docx" | "pdf";
  busy: boolean;
  findText: string;
  replacementText: string;
  documentText: string;
  pageText: string;
  pageOrder: string;
  onFindText: (value: string) => void;
  onReplacementText: (value: string) => void;
  onDocumentText: (value: string) => void;
  onPageText: (value: string) => void;
  onPageOrder: (value: string) => void;
  onPatch: (patch: DocumentPatch) => void;
  onConvert: (format: string, pages?: number[]) => void;
  pdfMergeFiles?: WorkspaceFile[];
  onMerge?: (fileIds: string[], outputName?: string) => void;
  onFormat: (preset: DocumentPreset) => void;
}) {
  const pages = parseNumberList(pageText);
  const order = parseNumberList(pageOrder);
  const pagesInvalid = Boolean(pageText.trim()) && !validPageList(pages);
  const orderInvalid = Boolean(pageOrder.trim()) && !validPageList(order);
  const [mergeFileId, setMergeFileId] = useState("");
  const [mergeOutputName, setMergeOutputName] = useState("merged-packet.pdf");
  return (
    <details className="document-lab">
      <summary>
        <span><WandSparkles size={15} /> Document lab</span>
        <small>Reveal advanced {kind.toUpperCase()} controls</small>
      </summary>
      {kind === "docx" ? (
        <div className="document-lab-body">
          <section>
            <strong>Format preset</strong>
            <p>Rebuild a semantic copy as the next local version.</p>
            <div className="lab-button-row">
              {(["research", "academic", "business"] as const).map((preset) => (
                <button key={preset} type="button" disabled={busy} onClick={() => onFormat(preset)}>{preset}</button>
              ))}
            </div>
          </section>
          <section>
            <strong>Replace or redact</strong>
            <label>Find text<input value={findText} onChange={(event) => onFindText(event.target.value)} /></label>
            <label>Replacement<input value={replacementText} onChange={(event) => onReplacementText(event.target.value)} /></label>
            <div className="lab-button-row">
              <button type="button" disabled={busy || !findText} onClick={() => onPatch({ action: "replace", find: findText, replacement: replacementText })}>Replace</button>
              <button type="button" disabled={busy || !findText} onClick={() => onPatch({ action: "redact", find: findText })}>Redact</button>
              <button type="button" disabled={busy} onClick={() => onPatch({ action: "remove_comments" })}>Remove comments</button>
            </div>
          </section>
          <section>
            <strong>Add paragraphs</strong>
            <label>Text<textarea rows={3} value={documentText} onChange={(event) => onDocumentText(event.target.value)} /></label>
            <div className="lab-button-row">
              <button type="button" disabled={busy || !documentText.trim()} onClick={() => onPatch({ action: "append", text: documentText })}>Append</button>
              <button type="button" disabled={busy || !documentText.trim()} onClick={() => onPatch({ action: "prepend", text: documentText })}>Prepend</button>
            </div>
          </section>
          <section>
            <strong>Derived formats</strong>
            <p>Create a separate file and keep the DOCX version intact.</p>
            <div className="lab-button-row wrap">
              {(["pdf", "html", "markdown", "text"] as const).map((format) => (
                <button key={format} type="button" disabled={busy} onClick={() => onConvert(format)}>{format === "text" ? "TXT" : format.toUpperCase()}</button>
              ))}
            </div>
          </section>
        </div>
      ) : (
        <div className="document-lab-body">
          <section>
            <strong>Target pages</strong>
            <label>Page numbers<input aria-invalid={pagesInvalid} inputMode="numeric" placeholder="1, 3, 5" value={pageText} onChange={(event) => onPageText(event.target.value)} /></label>
            {pagesInvalid ? <small className="field-error" role="alert">Use positive page numbers separated by commas.</small> : null}
            <p>Leave empty to apply rotation or watermark to every page.</p>
            <div className="lab-button-row wrap">
              <button type="button" disabled={busy || pagesInvalid} onClick={() => onPatch({ action: "rotate_pages", pages, degrees: 90 })}>Rotate 90°</button>
              <button type="button" disabled={busy || pagesInvalid || !pages?.length} onClick={() => onPatch({ action: "delete_pages", pages })}>Delete</button>
              <button type="button" disabled={busy || pagesInvalid || !pages?.length} onClick={() => onConvert("pdf", pages)}>Extract</button>
            </div>
          </section>
          <section>
            <strong>Reorder pages</strong>
            <label>Complete order<input aria-invalid={orderInvalid} inputMode="numeric" placeholder="3, 1, 2" value={pageOrder} onChange={(event) => onPageOrder(event.target.value)} /></label>
            {orderInvalid ? <small className="field-error" role="alert">Use positive page numbers separated by commas.</small> : null}
            <button type="button" disabled={busy || orderInvalid || !order?.length} onClick={() => onPatch({ action: "reorder_pages", order })}>Apply order</button>
          </section>
          {onMerge ? <section>
            <strong>Append a PDF</strong>
            <label>Source PDF
              <select value={mergeFileId} onChange={(event) => setMergeFileId(event.target.value)}>
                <option value="">Choose a local PDF</option>
                {(pdfMergeFiles ?? []).map((file) => <option key={file.id} value={file.id}>{file.name}</option>)}
              </select>
            </label>
            <label>Output filename<input value={mergeOutputName} onChange={(event) => setMergeOutputName(event.target.value)} /></label>
            <button type="button" disabled={busy || !mergeFileId || !mergeOutputName.trim()} onClick={() => onMerge([mergeFileId], mergeOutputName.trim())}>Merge PDFs</button>
          </section> : null}
          <section>
            <strong>Watermark</strong>
            <label>Watermark text<input placeholder="DRAFT" value={documentText} onChange={(event) => onDocumentText(event.target.value)} /></label>
            <button type="button" disabled={busy || pagesInvalid || !documentText.trim()} onClick={() => onPatch({ action: "watermark", text: documentText, pages })}>Apply watermark</button>
          </section>
        </div>
      )}
    </details>
  );
}

function Preview({
  file,
  inspection,
  workspace,
}: {
  file?: WorkspaceFile;
  inspection: Inspection;
  workspace: "research" | "operations";
}) {
  if (!file) return <EmptyPreview />;
  if (file.kind === "docx")
    return !file.demo ? <RealFilePreview file={file} inspection={inspection} /> : <DocumentPreview workspace={workspace} />;
  if (!file.demo) return <RealFilePreview file={file} inspection={inspection} />;
  if (file.kind === "table")
    return (
      <article
        className="artifact-card dataset-preview"
        aria-label="Dataset preview"
      >
        <div className="artifact-kicker">LOCAL DATASET · READ-ONLY QUERY</div>
        <h1>Quarterly sales</h1>
        <p>
          Schema-aware preview with bounded output. No external connections.
        </p>
        <div className="mini-query">
          SELECT region, revenue, growth FROM sales LIMIT 5;
        </div>
        <table>
          <thead>
            <tr>
              <th>Region</th>
              <th>Revenue</th>
              <th>Growth</th>
            </tr>
          </thead>
          <tbody>
            {[
              ["Northwest", "$1.48M", "18.6%"],
              ["Northeast", "$1.04M", "12.4%"],
              ["Central", "$0.91M", "8.7%"],
              ["Southeast", "$0.83M", "5.2%"],
            ].map((row) => (
              <tr key={row[0]}>
                {row.map((cell) => (
                  <td key={cell}>{cell}</td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </article>
    );
  if (file.kind === "image")
    return (
      <article className="artifact-card image-preview">
        <div className="artifact-kicker">IMAGE · LOCAL CANVAS</div>
        <h1>Regional trend</h1>
        <div className="visual-chart">
          {[42, 59, 51, 76, 68, 88, 81, 96].map((value, index) => (
            <i key={index} style={{ height: `${value}%` }} />
          ))}
        </div>
        <div className="image-metrics">
          <span>1600 × 900</span>
          <span>PNG</span>
          <span>sRGB</span>
        </div>
      </article>
    );
  if (file.kind === "pdf")
    return (
      <article className="pdf-preview" aria-label="PDF page preview">
        <div className="pdf-pages">
          <span>1</span>
          <span>2</span>
          <span>3</span>
        </div>
        <div className="pdf-sheet">
          <div className="artifact-kicker">APPENDIX A</div>
          <h1>Methodology</h1>
          <p>Regional definitions and confidence model</p>
          <div className="pdf-lines" />
          <footer>Page 1 of 8</footer>
        </div>
      </article>
    );
  if (file.kind === "text")
    return (
      <article className="artifact-card text-preview">
        <div className="artifact-kicker">MARKDOWN · LOCAL PARSER</div>
        <pre>{inspection.preview}</pre>
      </article>
    );
  if (file.kind === "pptx")
    return (
      <article className="slides-preview">
        <div className="slide-thumbs">
          <span />
          <span />
          <span />
        </div>
        <div className="slide-canvas">
          <div className="artifact-kicker">BOARD READOUT</div>
          <h1>Regional performance</h1>
          <p>Momentum, efficiency, and next-quarter priorities</p>
          <div className="slide-grid">
            <i />
            <i />
            <i />
          </div>
          <small>Read-only extraction</small>
        </div>
      </article>
    );
  return (
    <article className="artifact-card media-preview">
      <div className="artifact-kicker">MEDIA · READ-ONLY PROBE</div>
      <div className="play-disc">
        <Video size={30} />
      </div>
      <h1>Customer interview</h1>
      <p>18:42 · 1920 × 1080 · H.264 / AAC</p>
      <div className="waveform">
        {Array.from({ length: 36 }, (_, index) => (
          <i key={index} style={{ height: `${20 + ((index * 37) % 70)}%` }} />
        ))}
      </div>
    </article>
  );
}

function EmptyPreview() {
  return (
    <article className="empty-preview" aria-label="Empty workspace">
      <div className="empty-preview-mark"><Sparkles size={24} /></div>
      <span className="artifact-kicker">TEMPORARY LOCAL WORKSPACE</span>
      <h1>Open. Drop. Ask. Clear.</h1>
      <p>Start a small file task without installing a task-specific toolchain. Your files stay in this browser until you clear the workspace.</p>
      <div className="empty-preview-steps">
        <span><strong>1</strong>Drop a file</span>
        <span><strong>2</strong>Ask your agent</span>
        <span><strong>3</strong>Download and clear</span>
      </div>
    </article>
  );
}

function RealFilePreview({ file, inspection }: { file: WorkspaceFile; inspection: Inspection }) {
  const sourceKey = `${file.id}:${file.version}`;
  const [source, setSource] = useState<{
    key: string;
    blob?: Blob;
    objectUrl?: string;
    error?: string;
  }>();
  const currentSource = source?.key === sourceKey ? source : undefined;
  const blob = currentSource?.blob;
  const objectUrl = currentSource?.objectUrl;
  const previewError = currentSource?.error;

  useEffect(() => {
    let active = true;
    let createdUrl: string | undefined;
    getFileBlob(file.id, file.version)
      .then((next) => {
        if (!next) throw new Error("This version has no local binary to preview.");
        if (file.kind !== "docx") {
          if (typeof URL.createObjectURL !== "function") {
            throw new Error("This browser cannot create a local preview URL.");
          }
          createdUrl = URL.createObjectURL(next);
        }
        if (active) {
          setSource({ key: sourceKey, blob: next, objectUrl: createdUrl });
        } else if (createdUrl) {
          URL.revokeObjectURL(createdUrl);
        }
      })
      .catch((error) => {
        if (active) {
          setSource({ key: sourceKey, error: error instanceof Error ? error.message : String(error) });
        }
      });
    return () => {
      active = false;
      if (createdUrl) URL.revokeObjectURL(createdUrl);
    };
  }, [file.id, file.kind, file.version, sourceKey]);

  if (file.kind === "docx") {
    return <DocxBinaryPreview file={file} blob={blob} error={previewError} />;
  }

  if (file.kind === "pdf") {
    return (
      <PdfCanvasPreview file={file} blob={blob} error={previewError} objectUrl={objectUrl} />
    );
  }

  if (file.kind === "image") {
    return (
      <article className="binary-preview image-live-preview" aria-label="Live local image preview">
        <BinaryPreviewHeader file={file} label="IMAGE · BROWSER DECODE" />
        {previewError ? <p className="preview-error">{previewError}</p> : objectUrl ? (
          // eslint-disable-next-line @next/next/no-img-element -- object URLs are local and cannot use the image optimizer.
          <img src={objectUrl} alt={`${file.name} local preview`} />
        ) : <p className="preview-loading">Decoding the local image…</p>}
      </article>
    );
  }

  if (file.kind === "media") {
    const video = file.mime.startsWith("video/");
    return (
      <article className="binary-preview media-live-result" aria-label="Live local media preview">
        <BinaryPreviewHeader file={file} label={`${video ? "VIDEO" : "AUDIO"} · NATIVE PLAYBACK`} />
        {previewError ? <p className="preview-error">{previewError}</p> : objectUrl ? (
          video
            ? <video controls preload="metadata" src={objectUrl}>Your browser cannot play this video.</video>
            : <audio controls preload="metadata" src={objectUrl}>Your browser cannot play this audio.</audio>
        ) : <p className="preview-loading">Preparing local playback…</p>}
      </article>
    );
  }

  return (
    <article className="artifact-card text-preview" aria-label="Parsed local file preview">
      <div className="artifact-kicker">{file.kind.toUpperCase()} · LIVE LOCAL RESULT</div>
      <h1>{inspection.title}</h1>
      <p>{file.name} · {formatBytes(file.size)} · v{file.version}</p>
      <div className="inspection-facts">
        {inspection.facts.map((fact) => (
          <div key={fact.label}><span>{fact.label}</span><strong>{fact.value}</strong></div>
        ))}
      </div>
      <pre>{inspection.preview ?? "Choose Inspect or Extract to build a local preview."}</pre>
    </article>
  );
}

function PdfCanvasPreview({
  file,
  blob,
  error,
  objectUrl,
}: {
  file: WorkspaceFile;
  blob?: Blob;
  error?: string;
  objectUrl?: string;
}) {
  const containerRef = useRef<HTMLDivElement>(null);
  const renderKey = `${file.id}:${file.version}`;
  const [renderState, setRenderState] = useState<{ key: string; error?: string }>();
  const currentRenderState = renderState?.key === renderKey ? renderState : undefined;
  const canvasUnavailable = typeof window !== "undefined" && typeof window.CanvasRenderingContext2D === "undefined";
  const renderError = currentRenderState?.error ?? (canvasUnavailable ? "This browser cannot render PDF pages to a local canvas." : undefined);
  const rendering = Boolean(!error && !canvasUnavailable && blob && !currentRenderState);

  useEffect(() => {
    let active = true;
    const container = containerRef.current;
    if (!blob || !container) return;
    container.replaceChildren();
    if (canvasUnavailable) return;
    let destroyLoadingTask: (() => Promise<void>) | undefined;
    import("pdfjs-dist/legacy/build/pdf.mjs")
      .then(async (pdfjs) => {
        pdfjs.GlobalWorkerOptions.workerSrc = (await import("pdfjs-dist/build/pdf.worker.min.mjs?url")).default;
        const loadingTask = pdfjs.getDocument({
          data: new Uint8Array(await blob.arrayBuffer()),
          useWorkerFetch: false,
          isOffscreenCanvasSupported: false,
          isImageDecoderSupported: false,
          verbosity: 0,
        });
        destroyLoadingTask = () => loadingTask.destroy();
        const document = await loadingTask.promise;
        const pageCount = Math.min(document.numPages, 6);
        for (let pageNumber = 1; pageNumber <= pageCount; pageNumber += 1) {
          const page = await document.getPage(pageNumber);
          const viewport = page.getViewport({ scale: 1.05 });
          const sheet = window.document.createElement("div");
          sheet.className = "pdf-canvas-sheet";
          const label = window.document.createElement("span");
          label.textContent = `PAGE ${pageNumber} / ${document.numPages}`;
          label.className = "pdf-canvas-label";
          const canvas = window.document.createElement("canvas");
          canvas.className = "pdf-canvas-page";
          canvas.width = Math.ceil(viewport.width);
          canvas.height = Math.ceil(viewport.height);
          canvas.style.aspectRatio = `${viewport.width} / ${viewport.height}`;
          sheet.appendChild(label);
          sheet.appendChild(canvas);
          container.appendChild(sheet);
          await page.render({ canvas, canvasContext: canvas.getContext("2d")!, viewport }).promise;
          page.cleanup();
        }
        await loadingTask.destroy();
        if (active) setRenderState({ key: renderKey });
      })
      .catch((nextError) => {
        if (destroyLoadingTask) void destroyLoadingTask();
        if (active) setRenderState({ key: renderKey, error: nextError instanceof Error ? nextError.message : String(nextError) });
      });
    return () => {
      active = false;
      if (destroyLoadingTask) void destroyLoadingTask();
      container.replaceChildren();
    };
  }, [blob, canvasUnavailable, renderKey]);

  return (
    <article className="binary-preview pdf-live-preview" aria-label="Live local PDF preview">
      <BinaryPreviewHeader file={file} label="PDF · BROWSER RENDER" />
      {error || renderError ? <p className="preview-error">{error ?? renderError}</p> : null}
      {rendering ? <p className="preview-loading">Rendering PDF pages locally…</p> : null}
      {!error && !renderError && !blob ? <p className="preview-loading">Loading the local PDF…</p> : null}
      <div ref={containerRef} className="pdf-canvas-root" />
      {renderError && objectUrl ? <iframe title={`${file.name} PDF fallback`} src={`${objectUrl}#toolbar=0&navpanes=0&view=FitH`} /> : null}
    </article>
  );
}

function BinaryPreviewHeader({ file, label }: { file: WorkspaceFile; label: string }) {
  return (
    <header className="binary-preview-header">
      <div>
        <span>{label}</span>
        <strong>{file.name}</strong>
      </div>
      <small>{formatBytes(file.size)} · v{file.version}</small>
    </header>
  );
}

function DocxBinaryPreview({
  file,
  blob,
  error,
}: {
  file: WorkspaceFile;
  blob?: Blob;
  error?: string;
}) {
  const containerRef = useRef<HTMLDivElement>(null);
  const renderKey = `${file.id}:${file.version}`;
  const [renderState, setRenderState] = useState<{ key: string; error?: string }>();
  const currentRenderState = renderState?.key === renderKey ? renderState : undefined;
  const renderError = currentRenderState?.error;
  const rendering = Boolean(!error && (!blob || !currentRenderState));

  useEffect(() => {
    let active = true;
    const container = containerRef.current;
    if (!blob || !container) return;
    container.replaceChildren();
    import("docx-preview")
      .then(({ renderAsync }) => renderAsync(blob, container, undefined, {
        breakPages: true,
        ignoreHeight: false,
        ignoreWidth: false,
        renderComments: true,
        renderFooters: true,
        renderHeaders: true,
      }))
      .then(() => {
        if (active) setRenderState({ key: renderKey });
      })
      .catch((nextError) => {
        if (!active) return;
        setRenderState({
          key: renderKey,
          error: nextError instanceof Error ? nextError.message : String(nextError),
        });
      });
    return () => {
      active = false;
      container.replaceChildren();
    };
  }, [blob, renderKey]);

  return (
    <article className="binary-preview docx-live-preview" aria-label="Live local DOCX preview">
      <BinaryPreviewHeader file={file} label="DOCX · LOCAL PAGE RENDER" />
      {error || renderError ? <p className="preview-error">{error ?? renderError}</p> : null}
      {rendering && !error && !renderError ? <p className="preview-loading">Rendering DOCX pages locally…</p> : null}
      <div ref={containerRef} className="docx-render-root" />
    </article>
  );
}

function DocumentPreview({
  workspace,
}: {
  workspace: "research" | "operations";
}) {
  return (
    <article
      className="document-page"
      aria-label="Research brief document preview"
    >
      <div className="doc-kicker">
        {workspace === "research"
          ? "NORTHSTAR RESEARCH · Q2 2026"
          : "NORTHSTAR OPERATIONS · WEEK 34"}
      </div>
      <h1>
        {workspace === "research" ? (
          <>
            Regional growth
            <br />
            performance
          </>
        ) : (
          <>
            Operating cadence
            <br />
            and priorities
          </>
        )}
      </h1>
      <p className="doc-deck">
        A concise review of momentum, efficiency, and the operating signals that
        matter next quarter.
      </p>
      <div className="doc-rule" />
      <section className="doc-summary">
        <div>
          <small>REVENUE</small>
          <strong>$4.82M</strong>
          <span>+18.6% QoQ</span>
        </div>
        <div>
          <small>TOP REGION</small>
          <strong>Northwest</strong>
          <span>31% of growth</span>
        </div>
        <div>
          <small>CONFIDENCE</small>
          <strong>High</strong>
          <span>12 checks passed</span>
        </div>
      </section>
      <h2>Executive summary</h2>
      <p>
        Revenue accelerated across three of four regions, with the Northwest
        contributing the strongest combination of volume and retention.
      </p>
      <div className="doc-callout">
        <span>01</span>
        <p>
          <strong>What changed</strong>Enterprise renewals outperformed plan
          while paid acquisition remained stable.
        </p>
      </div>
      <div className="doc-chart" role="img" aria-label="Quarterly performance bar chart">
        {[62, 76, 58, 91, 72, 84].map((height, index) => (
          <i key={index} style={{ height: `${height}%` }} />
        ))}
      </div>
      <footer>
        <span>Agent File Workbench</span>
        <span>1</span>
      </footer>
    </article>
  );
}

function replaceExtension(name: string, extension: string) {
  return `${name.replace(/\.[^.]+$/, "")}.${extension}`;
}

function parseDataQuery(value: unknown): DataQuery {
  if (value == null) return {};
  if (typeof value !== "object" || Array.isArray(value)) throw new Error("data must be a DataFrame query object.");
  const source = value as Record<string, unknown>;
  return {
    sheet: source.sheet == null ? undefined : String(source.sheet),
    joins: Array.isArray(source.joins) ? source.joins.map((item) => {
      const join = item as Record<string, unknown>;
      return {
        fileId: String(join.fileId),
        alias: join.alias == null ? undefined : String(join.alias),
        sheet: join.sheet == null ? undefined : String(join.sheet),
        type: join.type == null ? undefined : String(join.type) as NonNullable<DataQuery["joins"]>[number]["type"],
        leftColumn: String(join.leftColumn),
        rightColumn: String(join.rightColumn),
      };
    }) : undefined,
    unions: Array.isArray(source.unions) ? source.unions.map((item) => {
      const union = item as Record<string, unknown>;
      return {
        fileId: String(union.fileId),
        sheet: union.sheet == null ? undefined : String(union.sheet),
      };
    }) : undefined,
    select: Array.isArray(source.select) ? source.select.map(String) : undefined,
    filters: Array.isArray(source.filters) ? source.filters.map((item) => {
      const filter = item as Record<string, unknown>;
      return {
        column: String(filter.column),
        operator: String(filter.operator) as NonNullable<DataQuery["filters"]>[number]["operator"],
        value: filter.value,
      };
    }) : undefined,
    groupBy: Array.isArray(source.groupBy) ? source.groupBy.map(String) : undefined,
    aggregations: Array.isArray(source.aggregations) ? source.aggregations.map((item) => {
      const aggregation = item as Record<string, unknown>;
      return {
        operation: String(aggregation.operation) as NonNullable<DataQuery["aggregations"]>[number]["operation"],
        column: aggregation.column == null ? undefined : String(aggregation.column),
        as: aggregation.as == null ? undefined : String(aggregation.as),
      };
    }) : undefined,
    sort: Array.isArray(source.sort) ? source.sort.map((item) => {
      const sort = item as Record<string, unknown>;
      return {
        column: String(sort.column),
        direction: sort.direction == null ? undefined : String(sort.direction) as "asc" | "desc",
      };
    }) : undefined,
    offset: source.offset == null ? undefined : Number(source.offset),
    limit: source.limit == null ? undefined : Number(source.limit),
  };
}

function parseDocumentFormat(source: Record<string, unknown>): DocumentFormatOptions {
  const margins = source.margins as Record<string, unknown> | undefined;
  return {
    preset: source.preset == null ? undefined : String(source.preset) as DocumentPreset,
    pageSize: source.pageSize == null ? undefined : String(source.pageSize) as "A4" | "letter",
    orientation: source.orientation == null ? undefined : String(source.orientation) as "portrait" | "landscape",
    margins: margins ? {
      top: margins.top == null ? undefined : Number(margins.top),
      right: margins.right == null ? undefined : Number(margins.right),
      bottom: margins.bottom == null ? undefined : Number(margins.bottom),
      left: margins.left == null ? undefined : Number(margins.left),
    } : undefined,
    bodyFont: source.bodyFont == null ? undefined : String(source.bodyFont),
    bodySize: source.bodySize == null ? undefined : Number(source.bodySize),
    lineSpacing: source.lineSpacing == null ? undefined : Number(source.lineSpacing),
    paragraphAfter: source.paragraphAfter == null ? undefined : Number(source.paragraphAfter),
    alignment: source.alignment == null ? undefined : String(source.alignment) as DocumentFormatOptions["alignment"],
    headerText: source.headerText == null ? undefined : String(source.headerText),
    footerText: source.footerText == null ? undefined : String(source.footerText),
    pageNumbers: source.pageNumbers == null ? undefined : Boolean(source.pageNumbers),
  };
}

function parseSpreadsheetCellStyle(source: Record<string, unknown>) {
  return {
    bold: source.bold == null ? undefined : Boolean(source.bold),
    italic: source.italic == null ? undefined : Boolean(source.italic),
    fontColor: source.fontColor == null ? undefined : String(source.fontColor),
    fillColor: source.fillColor == null ? undefined : String(source.fillColor),
    numberFormat: source.numberFormat == null ? undefined : String(source.numberFormat),
    horizontal: source.horizontal == null ? undefined : String(source.horizontal) as "left" | "center" | "right",
    vertical: source.vertical == null ? undefined : String(source.vertical) as "top" | "middle" | "bottom",
    wrapText: source.wrapText == null ? undefined : Boolean(source.wrapText),
  };
}

function parseSpreadsheetWorkbook(value: unknown): SpreadsheetWorkbookSpec {
  if (!value || typeof value !== "object" || Array.isArray(value)) throw new Error("workbook is required for create_workbook.");
  const source = value as Record<string, unknown>;
  if (!Array.isArray(source.sheets)) throw new Error("workbook.sheets is required for create_workbook.");
  return {
    name: String(source.name ?? ""),
    sheets: source.sheets.map((item) => {
      if (!item || typeof item !== "object" || Array.isArray(item)) throw new Error("Each workbook sheet must be an object.");
      const sheet = item as Record<string, unknown>;
      const parseRows = (rows: unknown) => Array.isArray(rows)
        ? rows.map((row) => Array.isArray(row) ? row.map((cell) => normalizeSpreadsheetValue(cell)) : (() => { throw new Error("Worksheet rows must be arrays."); })())
        : undefined;
      const parseCells = (cells: unknown) => Array.isArray(cells)
        ? cells.map((item) => {
            if (!item || typeof item !== "object" || Array.isArray(item)) throw new Error("Worksheet cells must be objects.");
            const cell = item as Record<string, unknown>;
            return {
              address: String(cell.address ?? ""),
              value: cell.value == null ? null : normalizeSpreadsheetValue(cell.value),
              formula: cell.formula == null ? undefined : String(cell.formula),
              result: cell.result === undefined ? undefined : normalizeSpreadsheetValue(cell.result),
              style: cell.style && typeof cell.style === "object" && !Array.isArray(cell.style) ? parseSpreadsheetCellStyle(cell.style as Record<string, unknown>) : undefined,
            };
          })
        : undefined;
      return {
        name: String(sheet.name ?? ""),
        title: sheet.title == null ? undefined : String(sheet.title),
        headers: Array.isArray(sheet.headers) ? sheet.headers.map(String) : undefined,
        rows: parseRows(sheet.rows),
        cells: parseCells(sheet.cells),
        titleRow: sheet.titleRow == null ? undefined : Number(sheet.titleRow),
        headerRow: sheet.headerRow == null ? undefined : Number(sheet.headerRow),
        freezeRows: sheet.freezeRows == null ? undefined : Number(sheet.freezeRows),
        freezeColumns: sheet.freezeColumns == null ? undefined : Number(sheet.freezeColumns),
        columnWidths: sheet.columnWidths && typeof sheet.columnWidths === "object" && !Array.isArray(sheet.columnWidths) ? Object.fromEntries(Object.entries(sheet.columnWidths as Record<string, unknown>).map(([key, width]) => [key, Number(width)])) : undefined,
        currencyColumns: Array.isArray(sheet.currencyColumns) ? sheet.currencyColumns.map(String) : undefined,
        percentageColumns: Array.isArray(sheet.percentageColumns) ? sheet.percentageColumns.map(String) : undefined,
        statusColumn: sheet.statusColumn == null ? undefined : String(sheet.statusColumn),
        statusStyles: sheet.statusStyles && typeof sheet.statusStyles === "object" && !Array.isArray(sheet.statusStyles)
          ? Object.fromEntries(Object.entries(sheet.statusStyles as Record<string, unknown>).map(([key, style]) => [key, style && typeof style === "object" && !Array.isArray(style) ? parseSpreadsheetCellStyle(style as Record<string, unknown>) : {}]))
          : undefined,
      };
    }),
  };
}

function normalizeSpreadsheetValue(value: unknown): string | number | boolean | null {
  if (value === null || value === undefined) return null;
  if (typeof value === "string" || typeof value === "number" || typeof value === "boolean") return value;
  throw new Error("Spreadsheet values must be strings, numbers, booleans, or null.");
}

function fileCapabilities(kind?: WorkspaceFile["kind"], category?: string) {
  const index = {
    docx: ["document_structure", "document_patch", "document_format", "document_convert", "preview_validation"],
    pdf: ["pdf_structure", "pdf_pages", "pdf_merge", "pdf_watermark", "pdf_forms", "preview_validation"],
    table: ["dataframe_profile", "dataframe_query", "dataframe_combine", "dataframe_export", "spreadsheet_patch", "spreadsheet_workbook", "preview_validation"],
    image: ["image_transform", "preview_validation"],
    text: ["structured_text", "document_convert", "preview_validation"],
    pptx: ["presentation_extract", "preview_validation"],
    media: ["media_probe", "preview_validation"],
  } as const;
  if (!kind) return { workflow: "workspace_file(list) → pass fileId directly → inspect → mutate with validate:true", supportedKinds: Object.keys(index) };
  if (!category) return { kind, categories: index[kind], next: "Call capabilities again with one category for its compact operation guide." };
  const details: Record<string, unknown> = {
    dataframe_profile: {
      tool: "extract_content",
      call: { mode: "profile", data: { limit: 20 } },
      returns: ["inferred DuckDB types", "missing counts", "unique counts", "numeric min/max/mean", "sample rows"],
    },
    dataframe_query: {
      tool: "extract_content",
      call: { mode: "query", data: { select: ["column"], filters: [{ column: "column", operator: "eq", value: "value" }], groupBy: ["column"], aggregations: [{ operation: "count", as: "rows" }], sort: [{ column: "rows", direction: "desc" }], limit: 20 } },
      operations: ["select", "filter", "group by", "count/sum/mean/min/max/median/nunique", "sort", "offset", "limit"],
    },
    dataframe_combine: {
      tool: "extract_content / convert_file",
      operations: ["choose an XLSX sheet", "UNION ALL BY NAME across fileIds", "inner/left/right/full join across fileIds"],
      note: "Use workspace_file(list) for IDs. The selected dataset is alias base; joined sources use the supplied alias or joined_1. Qualify join projections such as base.customer_id and customers.name.",
    },
    dataframe_export: {
      tool: "convert_file",
      formats: ["csv", "json", "jsonl", "xlsx", "parquet"],
      note: "Pass the same optional data pipeline to materialize only the computed result.",
    },
    document_structure: { tool: "inspect_file / extract_content", returns: ["paragraphs", "headings", "tables", "headers/footers", "images", "comments", "footnotes", "tracked changes", "compatibility warnings"] },
    spreadsheet_patch: { tool: "patch_document", action: "set_cells", operations: ["write scalar values", "write formulas", "target an XLSX worksheet by name", "create/rename/delete/configure worksheets", "set frozen rows/columns and column widths"], note: "Cell addresses use A1 notation and create a new workbook version. Use sheetAction with fileId for worksheet lifecycle changes." },
    spreadsheet_workbook: { tool: "patch_document", action: "create_workbook", operations: ["create multiple worksheets in explicit order", "write title, headers, rows, or A1 cells", "currency/percentage formats", "status fills", "freeze panes", "column widths"], note: "Provide workbook.name and workbook.sheets; each sheet accepts title, headers/rows or cells plus presentation settings. Add validate:true for an inline structural check." },
    document_patch: { tool: "patch_document", operations: ["replace across runs", "scope replace/fill by heading or paragraph", "fill {{template}} fields", "batch DOCX table cells", "insert/delete/style paragraphs by index or exact anchor", "remove comments", "redact", "append/prepend", "metadata"], note: "Use insert_paragraphs for semantic DOCX insertion, paragraphTargets for deletion/style, remove_comments to clean package parts, and validate:true to return validation in the same call." },
    document_format: { tool: "format_document", controls: ["research/academic/business preset", "A4/Letter", "portrait/landscape", "millimeter margins", "font/size", "line and paragraph spacing", "alignment", "header/footer", "page numbers"] },
    document_convert: { tool: "convert_file", formats: ["docx", "pdf", "html", "markdown", "text"] },
    pdf_structure: { tool: "inspect_file / extract_content", returns: ["pages", "sizes", "rotation", "form field names/types", "metadata", "encryption", "PDF.js text layer by page", "pages without a text layer"] },
    pdf_pages: { tool: "patch_document / convert_file", operations: ["rotate", "delete", "reorder", "extract"] },
    pdf_merge: { tool: "convert_file", note: "Pass the base PDF as fileId and additional PDF fileIds in order; validate:true validates the merged artifact in the same call." },
    pdf_watermark: { tool: "patch_document", action: "watermark" },
    pdf_forms: { tool: "patch_document", action: "fill_form", operations: ["fill text", "toggle checkbox", "select dropdown/radio/options", "optionally flatten fields"], note: "Call inspect_file first to obtain exact field names and types." },
    preview_validation: { tools: ["render_preview", "validate_file"], note: "Pass fileId directly to validate_file; render_preview follows the currently selected file. Mutations and conversions also accept validate:true." },
  };
  const detail = details[category];
  if (!detail || !index[kind].includes(category as never)) throw new Error(`${category} is not a capability category for ${kind}.`);
  return { kind, category, ...detail as object };
}

function nameForMime(name: string, mime: string) {
  const extension =
    mime === "image/webp"
      ? "webp"
      : mime === "image/png"
        ? "png"
        : mime === "text/html"
          ? "html"
          : mime === "text/markdown"
            ? "md"
            : mime === "application/json"
              ? "json"
              : undefined;
  return extension ? replaceExtension(name, extension) : name;
}

function mimeForFileName(name: string, fallback: string) {
  const extension = name.split('.').pop()?.toLowerCase();
  return {
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    pdf: 'application/pdf',
    csv: 'text/csv',
    json: 'application/json',
    jsonl: 'application/x-ndjson',
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    parquet: 'application/vnd.apache.parquet',
    txt: 'text/plain',
    md: 'text/markdown',
    html: 'text/html',
  }[extension ?? ''] ?? fallback;
}

function parseNumberList(value: string) {
  if (!value.trim()) return undefined;
  return value.split(/[\s,]+/).filter(Boolean).map((part) => Number(part));
}

function validPageList(value?: number[]) {
  return value !== undefined && value.length > 0 && value.every((page) => Number.isInteger(page) && page > 0);
}
