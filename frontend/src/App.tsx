import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import type { ChangeEvent, FormEvent, ReactNode } from "react";
import {
  AlertCircle,
  ArrowDownToLine,
  ArrowUpFromLine,
  Braces,
  Check,
  ChevronDown,
  CircleCheck,
  Code2,
  Copy,
  FileCode2,
  FileText,
  Layers3,
  LoaderCircle,
  RefreshCw,
  Send,
  Sparkles,
  X,
} from "lucide-react";

const API_BASE = (
  import.meta.env.VITE_API_BASE_URL ??
  (import.meta.env.DEV ? "http://127.0.0.1:8000" : "")
).replace(/\/$/, "");

type Diagnostic = {
  severity: string;
  message: string;
};

type Variable = {
  name: string;
  formatting_switches: string[];
  scope: string | null;
};

type LoopNode = {
  dataset: string;
  depth: number;
  fields: string[];
  children: LoopNode[];
};

type Condition = {
  source: string;
  condition: string | null;
  then: string | null;
  else: string | null;
};

type Transpilation = {
  ast: {
    variables: Variable[];
    loops: LoopNode[];
    conditions: Condition[];
  };
  diagnostics: Diagnostic[];
  schema: Record<string, unknown>;
  sample_data: Record<string, unknown>;
  template_html: string;
  filename: string;
};

type EditorTab = "json" | "template";
type Provider = "docusign" | "onespan";

type Signer = {
  name: string;
  email: string;
};

type EsignResult = {
  provider: Provider;
  endpoint: string;
  payload: Record<string, unknown>;
  note: string;
};

async function requestJson<T>(path: string, init?: RequestInit): Promise<T> {
  const response = await fetch(`${API_BASE}${path}`, init);
  if (!response.ok) {
    let detail = `Request failed (${response.status})`;
    try {
      const body = (await response.json()) as { detail?: string };
      if (body.detail) detail = body.detail;
    } catch {
      detail = response.statusText || detail;
    }
    throw new Error(detail);
  }
  return (await response.json()) as T;
}

function LoopTree({ nodes, depth = 0 }: { nodes: LoopNode[]; depth?: number }) {
  return (
    <div className="loop-tree">
      {nodes.map((node, index) => (
        <div className="loop-node" key={`${node.dataset}-${depth}-${index}`}>
          <div className="loop-node-heading">
            <span className="loop-symbol">↻</span>
            <span>{node.dataset}</span>
            <span className="loop-depth">L{depth + 1}</span>
          </div>
          {node.fields.length > 0 && (
            <div className="loop-fields">
              {node.fields.map((field) => (
                <span className="field-chip" key={field}>
                  {field}
                </span>
              ))}
            </div>
          )}
          {node.children.length > 0 && (
            <div className="nested-loop">
              <LoopTree nodes={node.children} depth={depth + 1} />
            </div>
          )}
        </div>
      ))}
    </div>
  );
}

function PanelHeading({
  icon,
  eyebrow,
  title,
  count,
}: {
  icon: ReactNode;
  eyebrow: string;
  title: string;
  count?: number;
}) {
  return (
    <div className="panel-heading">
      <div className="panel-heading-icon">{icon}</div>
      <div>
        <div className="panel-eyebrow">{eyebrow}</div>
        <h2>{title}</h2>
      </div>
      {count !== undefined && <span className="count-badge">{count}</span>}
    </div>
  );
}

function App() {
  const [document, setDocument] = useState<Transpilation | null>(null);
  const [activeTab, setActiveTab] = useState<EditorTab>("json");
  const [jsonText, setJsonText] = useState("");
  const [jsonError, setJsonError] = useState<string | null>(null);
  const [pdfUrl, setPdfUrl] = useState<string | null>(null);
  const [rendering, setRendering] = useState(false);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [previewError, setPreviewError] = useState<string | null>(null);
  const [refreshIndex, setRefreshIndex] = useState(0);
  const [showSignerModal, setShowSignerModal] = useState(false);
  const [provider, setProvider] = useState<Provider>("docusign");
  const [signer, setSigner] = useState<Signer>({
    name: "Jordan Lee",
    email: "jordan.lee@example.com",
  });
  const [emailSubject, setEmailSubject] = useState("Please review and sign");
  const [esignResult, setEsignResult] = useState<EsignResult | null>(null);
  const [signerError, setSignerError] = useState<string | null>(null);
  const [copied, setCopied] = useState(false);
  const uploadRef = useRef<HTMLInputElement>(null);
  const renderSequence = useRef(0);

  const loadDocument = useCallback(async (loader: () => Promise<Transpilation>) => {
    setLoading(true);
    setError(null);
    setPreviewError(null);
    setPdfUrl(null);
    setEsignResult(null);
    try {
      const result = await loader();
      setDocument(result);
      setJsonText(JSON.stringify(result.sample_data, null, 2));
      setJsonError(null);
    } catch (loadError) {
      setError(loadError instanceof Error ? loadError.message : "Could not load template.");
    } finally {
      setLoading(false);
    }
  }, []);

  const loadSample = useCallback(
    (sample: "quote" | "msa") =>
      loadDocument(() => requestJson<Transpilation>(`/api/sample/${sample}`)),
    [loadDocument],
  );

  useEffect(() => {
    void loadSample("quote");
  }, [loadSample]);

  const parsedData = useMemo(() => {
    try {
      const value: unknown = JSON.parse(jsonText);
      if (!value || Array.isArray(value) || typeof value !== "object") {
        return { data: null, error: "The payload must be a JSON object." };
      }
      return { data: value as Record<string, unknown>, error: null };
    } catch (parseError) {
      return {
        data: null,
        error: parseError instanceof Error ? parseError.message : "Invalid JSON.",
      };
    }
  }, [jsonText]);

  useEffect(() => {
    if (!document || loading) {
      setRendering(false);
      return;
    }
    if (!parsedData.data) {
      setPdfUrl(null);
      setRendering(false);
      return;
    }
    const sequence = ++renderSequence.current;
    const controller = new AbortController();
    const timer = window.setTimeout(async () => {
      setRendering(true);
      try {
        const response = await fetch(`${API_BASE}/api/render`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            template_html: document.template_html,
            data: parsedData.data,
            filename: document.filename.replace(/\.docx$/i, ".pdf"),
          }),
          signal: controller.signal,
        });
        if (!response.ok) {
          let message = `Preview failed (${response.status})`;
          try {
            const body = (await response.json()) as { detail?: string };
            if (body.detail) message = body.detail;
          } catch {
            message = response.statusText || message;
          }
          throw new Error(message);
        }
        const blob = await response.blob();
        if (sequence !== renderSequence.current) return;
        const nextUrl = URL.createObjectURL(blob);
        setPdfUrl((previousUrl) => {
          if (previousUrl) URL.revokeObjectURL(previousUrl);
          return nextUrl;
        });
        setPreviewError(null);
      } catch (renderError) {
        if (controller.signal.aborted) return;
        if (sequence === renderSequence.current) {
          setPreviewError(renderError instanceof Error ? renderError.message : "PDF preview failed.");
        }
      } finally {
        if (sequence === renderSequence.current) setRendering(false);
      }
    }, 450);

    return () => {
      window.clearTimeout(timer);
      controller.abort();
    };
  }, [document, parsedData.data, loading, refreshIndex]);

  useEffect(
    () => () => {
      if (pdfUrl) URL.revokeObjectURL(pdfUrl);
    },
    [pdfUrl],
  );

  const handleUpload = async (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file) return;
    if (!file.name.toLowerCase().endsWith(".docx")) {
      setError("Choose a Microsoft Word .docx file.");
      return;
    }
    const formData = new FormData();
    formData.append("file", file);
    await loadDocument(() =>
      requestJson<Transpilation>("/api/transpile", {
        method: "POST",
        body: formData,
      }),
    );
  };

  const handleJsonChange = (value: string) => {
    setJsonText(value);
    try {
      const parsed: unknown = JSON.parse(value);
      setJsonError(
        parsed && !Array.isArray(parsed) && typeof parsed === "object"
          ? null
          : "The payload must be a JSON object.",
      );
    } catch (parseError) {
      setJsonError(parseError instanceof Error ? parseError.message : "Invalid JSON.");
    }
  };

  const generateEsignPayload = async (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    if (!document || !parsedData.data) {
      setSignerError("Fix the JSON payload before generating the signing request.");
      return;
    }
    setSignerError(null);
    try {
      const result = await requestJson<EsignResult>("/api/esign-payload", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          template_html: document.template_html,
          data: parsedData.data,
          provider,
          document_name: document.filename.replace(/\.docx$/i, ""),
          email_subject: emailSubject,
          recipients: [signer],
        }),
      });
      setEsignResult(result);
    } catch (generationError) {
      setSignerError(
        generationError instanceof Error ? generationError.message : "Could not create payload.",
      );
    }
  };

  const copyPayload = async () => {
    if (!esignResult) return;
    try {
      await navigator.clipboard.writeText(JSON.stringify(esignResult.payload, null, 2));
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1800);
    } catch {
      setSignerError("Clipboard access was denied. Select and copy the payload instead.");
    }
  };

  const downloadPayload = () => {
    if (!esignResult) return;
    const blob = new Blob([JSON.stringify(esignResult.payload, null, 2)], {
      type: "application/json",
    });
    const url = URL.createObjectURL(blob);
    const link = window.document.createElement("a");
    link.href = url;
    link.download = `${esignResult.provider}-signing-payload.json`;
    link.click();
    URL.revokeObjectURL(url);
  };

  const loopCount = (nodes: LoopNode[]): number =>
    nodes.reduce((count, node) => count + 1 + loopCount(node.children), 0);

  const closeModal = () => {
    setShowSignerModal(false);
    setSignerError(null);
    setEsignResult(null);
  };

  return (
    <main className="app-shell">
      <header className="topbar">
        <a className="brand" href="/" aria-label="OpenDocGen home">
          <span className="brand-mark">
            <FileText size={19} strokeWidth={2.25} />
          </span>
          <span className="brand-name">
            OpenDoc<span>Gen</span>
          </span>
          <span className="brand-divider" />
          <span className="workspace-label">Template studio</span>
        </a>
        <div className="topbar-actions">
          <div className="connection-indicator">
            <span className={`connection-dot ${error ? "is-error" : ""}`} />
            {error ? "Check connection" : "API connected"}
          </div>
          <button
            className="button button-quiet sample-quote-button"
            type="button"
            onClick={() => void loadSample("quote")}
            disabled={loading}
            title="Load Sample Conga Quote Template"
          >
            <Sparkles size={15} />
            Load sample quote
          </button>
          <button
            className="button button-quiet"
            type="button"
            onClick={() => void loadSample("msa")}
            disabled={loading}
          >
            <FileText size={15} />
            Load MSA sample
          </button>
          <button
            className="button button-secondary"
            type="button"
            onClick={() => uploadRef.current?.click()}
            disabled={loading}
          >
            <ArrowUpFromLine size={15} />
            Import template
          </button>
          <input
            ref={uploadRef}
            className="visually-hidden"
            type="file"
            accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            onChange={(event) => void handleUpload(event)}
          />
        </div>
      </header>

      <section className="workspace-heading">
        <div className="workspace-title-group">
          <div className="workspace-kicker">
            <Sparkles size={14} />
            Conga migration workspace
          </div>
          <h1>Template studio</h1>
          <p>Inspect, transform, and preview your legacy documents in one place.</p>
        </div>
        <div className="document-chip">
          <span className="document-chip-icon">
            <FileText size={16} />
          </span>
          <span className="document-name">{document?.filename ?? "Loading template..."}</span>
          {document && <span className="document-type">DOCX</span>}
        </div>
      </section>

      <section className="studio-grid" aria-label="Template workspace">
        <aside className="panel ast-panel">
          <PanelHeading
            icon={<Layers3 size={17} />}
            eyebrow="01 · DISCOVER"
            title="Template AST"
          />
          <div className="panel-scroll ast-scroll">
            {loading ? (
              <div className="panel-loading">
                <LoaderCircle className="spin" size={18} />
                Reading template
              </div>
            ) : document ? (
              <>
                <section className="ast-section">
                  <div className="section-title-row">
                    <h3>Merge fields</h3>
                    <span className="section-count">{document.ast.variables.length}</span>
                  </div>
                  <div className="variable-list">
                    {document.ast.variables.map((variable) => (
                      <div className="variable-row" key={variable.name}>
                        <code>{variable.name}</code>
                        {variable.formatting_switches.map((format) => (
                          <span className="format-badge" key={format}>
                            {format.replaceAll('"', "")}
                          </span>
                        ))}
                      </div>
                    ))}
                    {document.ast.variables.length === 0 && (
                      <p className="empty-note">No merge fields detected.</p>
                    )}
                  </div>
                </section>

                <section className="ast-section">
                  <div className="section-title-row">
                    <h3>Repeating regions</h3>
                    <span className="section-count">{loopCount(document.ast.loops)}</span>
                  </div>
                  {document.ast.loops.length > 0 ? (
                    <LoopTree nodes={document.ast.loops} />
                  ) : (
                    <p className="empty-note">No repeating regions detected.</p>
                  )}
                </section>

                <section className="ast-section">
                  <div className="section-title-row">
                    <h3>Conditional logic</h3>
                    <span className="section-count">{document.ast.conditions.length}</span>
                  </div>
                  {document.ast.conditions.length > 0 ? (
                    <div className="condition-list">
                      {document.ast.conditions.map((condition, index) => (
                        <div className="condition-card" key={`${condition.source}-${index}`}>
                          <div className="condition-card-title">
                            <span className="if-token">IF</span>
                            <code>{condition.condition ?? "Unparsed expression"}</code>
                          </div>
                          {condition.then && (
                            <div className="condition-branch">
                              <span className="branch-label then-label">THEN</span>
                              <span>{condition.then}</span>
                            </div>
                          )}
                          {condition.else && (
                            <div className="condition-branch">
                              <span className="branch-label else-label">ELSE</span>
                              <span>{condition.else}</span>
                            </div>
                          )}
                        </div>
                      ))}
                    </div>
                  ) : (
                    <p className="empty-note">No conditional fields detected.</p>
                  )}
                </section>

                <section className="ast-section diagnostics-section">
                  <div className="section-title-row">
                    <h3>Diagnostics</h3>
                    <span className={`section-count ${document.diagnostics.length ? "warning-count" : ""}`}>
                      {document.diagnostics.length}
                    </span>
                  </div>
                  {document.diagnostics.length ? (
                    document.diagnostics.map((diagnostic, index) => (
                      <div className="diagnostic-item" key={`${diagnostic.message}-${index}`}>
                        <AlertCircle size={14} />
                        <span>{diagnostic.message}</span>
                      </div>
                    ))
                  ) : (
                    <div className="diagnostic-ok">
                      <CircleCheck size={14} />
                      No parsing issues found
                    </div>
                  )}
                </section>
              </>
            ) : (
              <div className="empty-state">
                <AlertCircle size={20} />
                <span>{error ?? "Load a template to inspect its structure."}</span>
              </div>
            )}
          </div>
          {document && (
            <div className="panel-footer">
              <span className="footer-status-dot" />
              Parsed successfully
              <span className="footer-meta">
                {document.ast.variables.length} fields · {loopCount(document.ast.loops)} loops
              </span>
            </div>
          )}
        </aside>

        <section className="panel editor-panel">
          <div className="editor-panel-header">
            <div className="editor-title">
              <PanelHeading
                icon={<Code2 size={17} />}
                eyebrow="02 · TRANSFORM"
                title="Transpiled output"
              />
            </div>
            <div className="editor-tabs" role="tablist" aria-label="Editor content">
              <button
                className={`editor-tab ${activeTab === "json" ? "is-active" : ""}`}
                type="button"
                role="tab"
                aria-selected={activeTab === "json"}
                onClick={() => setActiveTab("json")}
              >
                <Braces size={14} />
                Mock JSON
              </button>
              <button
                className={`editor-tab ${activeTab === "template" ? "is-active" : ""}`}
                type="button"
                role="tab"
                aria-selected={activeTab === "template"}
                onClick={() => setActiveTab("template")}
              >
                <FileCode2 size={14} />
                Jinja + HTML
              </button>
            </div>
          </div>

          <div className="editor-subbar">
            <div className="editor-file-label">
              <span className="file-indicator" />
              {activeTab === "json" ? "salesforce-payload.json" : "transpiled-template.html"}
            </div>
            {activeTab === "json" ? (
              <span className={`validation-state ${jsonError ? "validation-error" : ""}`}>
                {jsonError ? <AlertCircle size={13} /> : <CircleCheck size={13} />}
                {jsonError ? "Invalid JSON" : "Valid JSON"}
              </span>
            ) : (
              <span className="read-only-label">READ ONLY</span>
            )}
          </div>

          <div className="editor-content">
            {loading ? (
              <div className="panel-loading editor-loading">
                <LoaderCircle className="spin" size={18} />
                Preparing editor
              </div>
            ) : activeTab === "json" ? (
              <textarea
                aria-label="Editable JSON payload"
                className={`code-editor json-editor ${jsonError ? "has-error" : ""}`}
                spellCheck={false}
                value={jsonText}
                onChange={(event) => handleJsonChange(event.target.value)}
              />
            ) : (
              <pre className="code-editor template-editor">
                <code>{document?.template_html ?? ""}</code>
              </pre>
            )}
          </div>

          <div className="editor-footer">
            <div className="editor-footer-left">
              <span className="footer-language">{activeTab === "json" ? "JSON" : "HTML · JINJA2"}</span>
              {activeTab === "json" && (
                <span>{jsonText.split("\n").length} lines</span>
              )}
            </div>
            {activeTab === "json" && (
              <button
                className="text-button"
                type="button"
                onClick={() => {
                  if (document) handleJsonChange(JSON.stringify(document.sample_data, null, 2));
                }}
              >
                <RefreshCw size={13} />
                Reset sample data
              </button>
            )}
          </div>
        </section>

        <section className="panel preview-panel">
          <div className="preview-heading">
            <PanelHeading
              icon={<FileText size={17} />}
              eyebrow="03 · PREVIEW"
              title="Rendered document"
            />
            <button
              className="icon-button"
              type="button"
              aria-label="Refresh PDF preview"
              title="Refresh preview"
              disabled={!document || !parsedData.data || rendering}
              onClick={() => setRefreshIndex((current) => current + 1)}
            >
              <RefreshCw size={15} className={rendering ? "spin" : ""} />
            </button>
          </div>
          <div className="preview-meta">
            <div className="preview-file-name">
              <span className="pdf-label">PDF</span>
              {document?.filename.replace(/\.docx$/i, ".pdf") ?? "preview.pdf"}
            </div>
            <span className={`preview-live ${rendering ? "is-updating" : ""}`}>
              <span />
              {rendering ? "Updating" : "Live"}
            </span>
          </div>
          <div className="pdf-stage">
            {pdfUrl && parsedData.data ? (
              <iframe
                className="pdf-frame"
                src={`${pdfUrl}#toolbar=0&navpanes=0`}
                title="Rendered document PDF preview"
              />
            ) : loading || rendering ? (
              <div className="preview-placeholder">
                <div className="preview-placeholder-icon">
                  <LoaderCircle className="spin" size={22} />
                </div>
                <strong>Rendering your document</strong>
                <span>Building a live PDF preview from the current payload.</span>
              </div>
            ) : (
              <div className="preview-placeholder">
                <div className="preview-placeholder-icon preview-error-icon">
                  <AlertCircle size={22} />
                </div>
                <strong>Preview unavailable</strong>
                <span>{jsonError ?? previewError ?? error ?? "Check your payload and try refreshing."}</span>
              </div>
            )}
          </div>
          <div className="preview-footer">
            <div className="preview-footer-copy">
              <span className="security-lock">✳</span>
              <span>Rendered locally · No data stored</span>
            </div>
            <button
              className="button button-sign"
              type="button"
              disabled={!document || !parsedData.data}
              onClick={() => setShowSignerModal(true)}
            >
              <Send size={14} />
              Generate e-sign payload
            </button>
          </div>
        </section>
      </section>

      {(error || previewError) && document && (
        <div className="toast-error" role="alert">
          <AlertCircle size={15} />
          <span>{previewError ?? error}</span>
          <button
            type="button"
            aria-label="Dismiss error"
            onClick={() => {
              setError(null);
              setPreviewError(null);
            }}
          >
            <X size={14} />
          </button>
        </div>
      )}

      {showSignerModal && (
        <div
          className="modal-backdrop"
          role="presentation"
          onMouseDown={(event) => {
            if (event.target === event.currentTarget) closeModal();
          }}
        >
          <section
            className={`esign-modal ${esignResult ? "has-result" : ""}`}
            role="dialog"
            aria-modal="true"
            aria-labelledby="esign-title"
          >
            <div className="modal-header">
              <div className="modal-heading">
                <div className="modal-icon">
                  <Send size={18} />
                </div>
                <div>
                  <span className="panel-eyebrow">ESIGN INTEGRATION</span>
                  <h2 id="esign-title">
                    {esignResult ? "Payload is ready" : "Prepare signing request"}
                  </h2>
                </div>
              </div>
              <button className="icon-button" type="button" aria-label="Close dialog" onClick={closeModal}>
                <X size={18} />
              </button>
            </div>

            {esignResult ? (
              <div className="payload-result">
                <div className="success-banner">
                  <CircleCheck size={16} />
                  <span>
                    {esignResult.provider === "docusign" ? "DocuSign" : "OneSpan Sign"} request prepared
                  </span>
                </div>
                <div className="endpoint-card">
                  <span>API ENDPOINT</span>
                  <code>{esignResult.endpoint}</code>
                </div>
                <p className="modal-note">{esignResult.note}</p>
                <div className="payload-toolbar">
                  <span>REQUEST BODY · JSON</span>
                  <div>
                    <button className="text-button" type="button" onClick={() => void copyPayload()}>
                      {copied ? <Check size={14} /> : <Copy size={14} />}
                      {copied ? "Copied" : "Copy"}
                    </button>
                    <button className="text-button" type="button" onClick={downloadPayload}>
                      <ArrowDownToLine size={14} />
                      Download
                    </button>
                  </div>
                </div>
                <pre className="payload-code">
                  <code>{JSON.stringify(esignResult.payload, null, 2)}</code>
                </pre>
                <div className="modal-actions">
                  <button className="button button-secondary" type="button" onClick={closeModal}>
                    Close
                  </button>
                  <button
                    className="button button-primary"
                    type="button"
                    onClick={() => setEsignResult(null)}
                  >
                    Edit recipient
                    <ChevronDown size={14} />
                  </button>
                </div>
              </div>
            ) : (
              <form className="signer-form" onSubmit={(event) => void generateEsignPayload(event)}>
                <p className="form-description">
                  Choose a provider and recipient. OpenDocGen will render the current document and
                  package it as a provider-ready API payload.
                </p>
                <label className="form-field">
                  <span>Signing provider</span>
                  <div className="select-wrap">
                    <select
                      value={provider}
                      onChange={(event) => setProvider(event.target.value as Provider)}
                    >
                      <option value="docusign">DocuSign</option>
                      <option value="onespan">OneSpan Sign</option>
                    </select>
                    <ChevronDown size={15} />
                  </div>
                </label>
                <div className="form-divider">
                  <span>RECIPIENT 01</span>
                </div>
                <label className="form-field">
                  <span>Full name</span>
                  <input
                    autoComplete="name"
                    required
                    value={signer.name}
                    onChange={(event) => setSigner((current) => ({ ...current, name: event.target.value }))}
                  />
                </label>
                <label className="form-field">
                  <span>Email address</span>
                  <input
                    autoComplete="email"
                    type="email"
                    required
                    value={signer.email}
                    onChange={(event) => setSigner((current) => ({ ...current, email: event.target.value }))}
                  />
                </label>
                <label className="form-field">
                  <span>Email subject</span>
                  <input
                    required
                    value={emailSubject}
                    onChange={(event) => setEmailSubject(event.target.value)}
                  />
                </label>
                {signerError && (
                  <div className="form-error" role="alert">
                    <AlertCircle size={14} />
                    {signerError}
                  </div>
                )}
                <div className="modal-security-note">
                  <AlertCircle size={15} />
                  This creates a payload only. Add provider authentication before sending it.
                </div>
                <div className="modal-actions">
                  <button className="button button-secondary" type="button" onClick={closeModal}>
                    Cancel
                  </button>
                  <button className="button button-primary" type="submit">
                    <Send size={14} />
                    Generate payload
                  </button>
                </div>
              </form>
            )}
          </section>
        </div>
      )}
    </main>
  );
}

export default App;
