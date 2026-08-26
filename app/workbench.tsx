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
  downloadBlob,
  formatDocx,
  inspectBlob,
  organizePdf,
  replaceDocxText,
  transformImage,
  transformText,
} from "../lib/engines";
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
    ["Query", "Preview rows", Table2],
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

export function Workbench() {
  const [workspace, setWorkspace] = useState<"research" | "operations">(
    "research",
  );
  const [files, setFiles] = useState<WorkspaceFile[]>(demoFiles);
  const [activeId, setActiveId] = useState("brief");
  const [history, setHistory] = useState<OperationRecord[]>(demoHistory);
  const [inspection, setInspection] = useState<Inspection>(demoInspection.docx);
  const [notice, setNotice] = useState("Research Report workspace loaded");
  const [busy, setBusy] = useState(false);
  const [mobileFiles, setMobileFiles] = useState(false);
  const [detailsOpen, setDetailsOpen] = useState(false);
  const [supportsWebMCP, setSupportsWebMCP] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);
  const activeFile = files.find((file) => file.id === activeId) ?? files[0];

  useEffect(() => {
    Promise.all([loadFiles(), loadHistory()]).then(
      ([storedFiles, storedHistory]) => {
        if (storedFiles.length) {
          setFiles(storedFiles);
          setHistory(storedHistory);
          setActiveId(storedFiles[0].id);
          setNotice("Local workspace restored");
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
    ) => {
      if (!activeFile) return;
      const fromVersion = activeFile.version;
      const toVersion = ["inspect", "validate", "export"].includes(operation)
        ? fromVersion
        : fromVersion + 1;
      const next = {
        ...activeFile,
        ...changes,
        version: toVersion,
        size: output?.size ?? activeFile.size,
        updatedAt: Date.now(),
      };
      if (!activeFile.demo) await saveFile(next, output);
      const record: OperationRecord = {
        id: crypto.randomUUID(),
        fileId: activeFile.id,
        actor,
        operation,
        summary,
        fromVersion,
        toVersion,
        timestamp: Date.now(),
      };
      if (!activeFile.demo) await saveHistory(record);
      setFiles((current) =>
        current.map((file) => (file.id === activeFile.id ? next : file)),
      );
      setHistory((current) => [record, ...current]);
      setNotice(summary);
      return next;
    },
    [activeFile],
  );

  const inspectActive = useCallback(
    async (actor: OperationRecord["actor"] = "human") => {
      if (!activeFile) throw new Error("No file is selected.");
      setBusy(true);
      const blob = activeFile.demo
        ? undefined
        : await getFileBlob(activeFile.id, activeFile.version);
      const result = activeFile.demo
        ? demoInspection[activeFile.kind]
        : await inspectBlob(activeFile, blob);
      setInspection(result);
      await recordOperation("inspect", `Inspected ${activeFile.name}`, actor);
      setBusy(false);
      return result;
    },
    [activeFile, recordOperation],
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

  const replaceActive = useCallback(
    async (find: string, replacement: string) => {
      if (!activeFile || activeFile.kind !== "docx")
        throw new Error("Select a DOCX before replacing text.");
      if (activeFile.demo) {
        await recordOperation(
          "document_replace",
          `Replaced “${find}” with “${replacement}”`,
          "agent",
        );
        return { replacements: 1, demo: true };
      }
      const source = await getFileBlob(activeFile.id, activeFile.version);
      if (!source)
        throw new Error("The selected DOCX version has no local binary.");
      const output = await replaceDocxText(source, find, replacement);
      await recordOperation(
        "document_replace",
        `Replaced “${find}” with “${replacement}”`,
        "agent",
        output,
      );
      return { replacements: 1, outputBytes: output.size };
    },
    [activeFile, recordOperation],
  );

  const validateActive = useCallback(
    async (actor: OperationRecord["actor"] = "human") => {
      const result = await inspectActive(actor);
      await recordOperation(
        "validate",
        result.warnings.length
          ? `Validation found ${result.warnings.length} warning${result.warnings.length > 1 ? "s" : ""}`
          : "Validation passed",
        actor,
      );
      return {
        passed: result.warnings.length === 0,
        warnings: result.warnings,
      };
    },
    [inspectActive, recordOperation],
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

  const restoreDemo = useCallback(async () => {
    await resetWorkspace();
    setWorkspace("research");
    setFiles(demoFiles);
    setActiveId("brief");
    setHistory(demoHistory);
    setInspection(demoInspection.docx);
    setNotice("Research Report demo restored");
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

  const tools = useMemo<ToolDefinition[]>(() => {
    const empty = {
      type: "object",
      properties: {},
      additionalProperties: false,
    };
    const always: ToolDefinition[] = [
      {
        name: "workspace_list_files",
        description:
          "List every file in the local workspace with IDs, types, and versions.",
        readOnly: true,
        schema: empty,
        execute: async () =>
          files.map(({ id, name, kind, size, version }) => ({
            id,
            name,
            kind,
            size,
            version,
          })),
      },
      {
        name: "workspace_select_file",
        description:
          "Select one workspace file by stable ID so file-specific tools become available.",
        schema: {
          type: "object",
          properties: {
            fileId: {
              type: "string",
              description: "Stable ID returned by workspace_list_files.",
            },
          },
          required: ["fileId"],
          additionalProperties: false,
        },
        execute: async ({ fileId }) => selectFile(String(fileId)),
      },
      {
        name: "workspace_get_history",
        description:
          "Read versioned human and agent operations for the selected local file.",
        readOnly: true,
        schema: empty,
        execute: async () =>
          history.filter((item) => item.fileId === activeFile?.id),
      },
      {
        name: "workspace_undo",
        description: "Restore the selected file to its previous local version.",
        schema: empty,
        execute: async () => undo("agent"),
      },
      {
        name: "file_inspect",
        description:
          "Inspect the selected file locally and return structural facts, a safe text preview, and compatibility warnings.",
        readOnly: true,
        schema: empty,
        execute: async () => inspectActive("agent"),
      },
      {
        name: "preview_show",
        description:
          "Bring the selected file preview into view and return its current preview model.",
        readOnly: true,
        schema: empty,
        execute: async () => {
          document
            .querySelector(".preview-panel")
            ?.scrollIntoView({ behavior: "smooth", block: "start" });
          return inspection;
        },
      },
    ];
    if (!activeFile) return always;
    const common = {
      inspect: (name: string, description: string): ToolDefinition => ({
        name,
        description,
        readOnly: true,
        schema: empty,
        execute: async () => inspectActive("agent"),
      }),
      transform: (name: string, description: string): ToolDefinition => ({
        name,
        description,
        schema: empty,
        execute: async () => transformActive("agent"),
      }),
      validate: (name: string, description: string): ToolDefinition => ({
        name,
        description,
        readOnly: true,
        schema: empty,
        execute: async () => validateActive("agent"),
      }),
      export: (name: string, description: string): ToolDefinition => ({
        name,
        description,
        schema: empty,
        execute: async () => exportActive("agent"),
      }),
    };
    const specific: Record<WorkspaceFile["kind"], ToolDefinition[]> = {
      docx: [
        common.inspect(
          "document_extract",
          "Extract the selected DOCX common semantic subset and compatibility report.",
        ),
        common.transform(
          "document_format",
          "Apply the research report formatting preset as a new local version.",
        ),
        {
          name: "document_replace",
          description:
            "Replace literal text in a single DOCX text run and save a new local version.",
          schema: {
            type: "object",
            properties: {
              find: {
                type: "string",
                minLength: 1,
                description: "Exact text to find.",
              },
              replacement: {
                type: "string",
                description: "Replacement text.",
              },
            },
            required: ["find", "replacement"],
            additionalProperties: false,
          },
          execute: async ({ find, replacement }) =>
            replaceActive(String(find), String(replacement)),
        },
        common.validate(
          "document_validate",
          "Validate DOCX structure and report unsupported layout features.",
        ),
        common.export(
          "document_export",
          "Download the selected DOCX version from local storage.",
        ),
      ],
      pdf: [
        common.inspect(
          "pdf_extract",
          "Inspect PDF pages and security locally.",
        ),
        common.transform(
          "pdf_organize",
          "Rotate the first page and save a new local version.",
        ),
        common.validate(
          "pdf_validate",
          "Validate PDF structure and blocking security features.",
        ),
      ],
      table: [
        common.inspect(
          "data_inspect",
          "Inspect tabular schema, counts, and a bounded sample.",
        ),
        common.transform(
          "data_query",
          "Materialize a bounded local data preview with no external connections.",
        ),
        common.export("data_convert", "Export the selected source dataset."),
      ],
      image: [
        common.inspect(
          "image_inspect",
          "Read image dimensions and browser decode compatibility.",
        ),
        common.transform(
          "image_transform",
          "Resize to at most 1280px and encode WebP locally.",
        ),
        common.export("image_export", "Download the current image version."),
      ],
      text: [
        common.inspect(
          "text_inspect",
          "Inspect text structure and a bounded preview.",
        ),
        common.transform(
          "text_transform",
          "Format JSON or convert Markdown and HTML locally.",
        ),
        common.export("text_export", "Download the current text version."),
      ],
      pptx: [
        common.inspect(
          "presentation_extract",
          "Read slide, note, media, and text structure without changing the PPTX.",
        ),
        common.validate(
          "presentation_validate",
          "Report presentation compatibility warnings; read-only.",
        ),
      ],
      media: [
        common.inspect(
          "media_probe",
          "Read native browser duration, resolution, and MIME metadata without uploading.",
        ),
        common.export(
          "media_export",
          "Download the unchanged local media source.",
        ),
      ],
    };
    return [...always, ...specific[activeFile.kind]];
  }, [
    activeFile,
    exportActive,
    files,
    history,
    inspectActive,
    inspection,
    replaceActive,
    selectFile,
    transformActive,
    undo,
    validateActive,
  ]);

  const runQuickAction = async (label: string) => {
    try {
      if (["Inspect", "Query", "Extract", "Probe"].includes(label))
        await inspectActive();
      else if (label === "Validate") await validateActive();
      else if (label === "Export") await exportActive();
      else await transformActive();
    } catch (error) {
      setBusy(false);
      setNotice(error instanceof Error ? error.message : String(error));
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
            {workspace === "research" ? "Research Report" : "Operations Pack"}{" "}
            <ChevronDown size={14} />
          </button>
        </div>
        <div className="context-actions">
          <button
            className="secondary-button"
            type="button"
            onClick={restoreDemo}
          >
            <RotateCcw size={15} /> Reset demo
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
              {activeFile?.kind.toUpperCase()} · v{activeFile?.version ?? 0} ·
              100%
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
                <strong>{tools.length} tools available</strong>
              </div>
              <p>
                The selected file controls which agent tools are registered.
                Every operation uses the same local engine as these buttons.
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

function Preview({
  file,
  inspection,
  workspace,
}: {
  file?: WorkspaceFile;
  inspection: Inspection;
  workspace: "research" | "operations";
}) {
  if (!file || file.kind === "docx")
    return <DocumentPreview workspace={workspace} />;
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
