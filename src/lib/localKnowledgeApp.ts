type PdfJsModule = typeof import("pdfjs-dist/build/pdf.min.mjs");
type JSZipType = any;
type StepDefinition = { id: string; label: string };
type BusyStepStatus = "pending" | "active" | "done";
type BusyStep = StepDefinition & { status: BusyStepStatus; detail: string };
type BusyProgress = { current: number; total: number; label: string };
type BusyState = {
  active: boolean;
  showOverlay: boolean;
  label: string;
  detail: string;
  progress: BusyProgress | null;
  steps: BusyStep[];
};
type KnowledgeBase = {
  id: string;
  name: string;
  description?: string;
  visibility?: string;
  embedding_model?: string;
  dimensions?: number;
  metadata?: unknown;
  [key: string]: any;
};
type AppState = {
  bases: KnowledgeBase[];
  selectedBaseId: string;
  conversationId: string;
  pendingRawFiles: File[];
  jsZipPromise: Promise<JSZipType> | null;
  pdfjsPromise: Promise<PdfJsModule> | null;
  busy: BusyState;
};
type Elements = {
  backendUrl: HTMLInputElement;
  tenantId: HTMLInputElement;
  token: HTMLTextAreaElement;
  responseModel: HTMLInputElement;
  maxChunks: HTMLInputElement;
  scoreThreshold: HTMLInputElement;
  checkAuth: HTMLButtonElement;
  refreshKnowledge: HTMLButtonElement;
  createKnowledge: HTMLButtonElement;
  knowledgeName: HTMLInputElement;
  knowledgeDescription: HTMLInputElement;
  visibility: HTMLSelectElement;
  divisionId: HTMLInputElement;
  subDivisionId: HTMLInputElement;
  shell: HTMLElement;
  knowledgeList: HTMLElement;
  selectedKnowledge: HTMLElement;
  rawFile: HTMLInputElement;
  uploadRaw: HTMLButtonElement;
  uploadRawActions: HTMLElement;
  rawSelectionList: HTMLElement;
  rawSelectionSummary: HTMLElement;
  jsonFile: HTMLInputElement;
  startChat: HTMLButtonElement;
  conversationId: HTMLInputElement;
  activeKnowledge: HTMLInputElement;
  question: HTMLTextAreaElement;
  sendQuestion: HTMLButtonElement;
  chatOutput: HTMLElement;
  log: HTMLPreElement;
  clearLog: HTMLButtonElement;
  busyOverlay: HTMLElement;
  busyTitle: HTMLElement;
  busyDetail: HTMLElement;
  busyProgress: HTMLElement;
  busyProgressLabel: HTMLElement;
  busyProgressValue: HTMLElement;
  busyProgressBar: HTMLElement;
  busySteps: HTMLElement;
};
type RunOptions = {
  overlay?: boolean;
  steps?: StepDefinition[];
  detail?: string;
};
type ApiFetchOptions = RequestInit & {
  headers?: Record<string, string>;
};
type ApiError = Error & {
  status?: number;
  data?: any;
};

const EMBEDDING_MODEL = "text-embedding-3-small";
const EMBEDDING_DIMENSIONS = 1536;
const DEFAULT_CHUNK_SIZE = 1400;
const DEFAULT_OVERLAP = 180;
const MAX_RAW_UPLOAD_TOTAL_BYTES = 8 * 1024 * 1024;
const PDFJS_WORKER_URL = new URL("pdfjs-dist/build/pdf.worker.min.mjs", import.meta.url).toString();
const OFFICE_FILE_EXTENSIONS = new Set(["docx", "docm", "xlsx", "xlsm", "pptx", "pptm"]);
const LEGACY_OFFICE_FILE_EXTENSIONS = new Set(["doc", "xls", "ppt"]);
const LOAD_KB_STEPS: StepDefinition[] = [{ id: "load", label: "Loading knowledge bases" }];
const CREATE_KB_STEPS: StepDefinition[] = [{ id: "create", label: "Creating knowledge base" }];
const DELETE_KB_STEPS: StepDefinition[] = [
  { id: "delete", label: "Deleting knowledge base" },
  { id: "refresh", label: "Refreshing knowledge bases" },
];
const RAW_FILE_STEPS: StepDefinition[] = [
  { id: "extract", label: "Extracting content" },
  { id: "chunk", label: "Chunking text" },
  { id: "upload", label: "Uploading chunks" },
  { id: "refresh", label: "Refreshing knowledge bases" },
];
const GENERATED_JSON_STEPS: StepDefinition[] = [
  { id: "validate", label: "Validating JSON payload" },
  { id: "upload", label: "Uploading chunks" },
  { id: "refresh", label: "Refreshing knowledge bases" },
];
const START_CHAT_STEPS: StepDefinition[] = [{ id: "conversation", label: "Creating conversation" }];
const SEND_QUESTION_STEPS: StepDefinition[] = [{ id: "response", label: "Waiting for response" }];
const TEXT_FILE_EXTENSIONS = new Set([
  "txt", "text", "md", "markdown", "mdx", "rst",
  "json", "jsonl", "ndjson", "csv", "tsv",
  "js", "jsx", "mjs", "cjs", "ts", "tsx",
  "py", "rb", "php", "java", "kt", "kts", "scala", "groovy",
  "c", "h", "cpp", "cc", "cxx", "hpp",
  "cs", "go", "rs", "swift", "m", "mm",
  "sh", "bash", "zsh", "fish", "ps1", "bat", "cmd",
  "sql", "graphql", "gql",
  "html", "htm", "xml", "xsd", "xsl", "svg",
  "css", "scss", "sass", "less",
  "yml", "yaml", "toml", "ini", "env", "properties",
  "vue", "svelte", "astro",
  "Dockerfile".toLowerCase(), "makefile".toLowerCase(),
  "tex", "log",
]);

let els!: Elements;
let isInitialized = false;

const state: AppState = {
  bases: [],
  selectedBaseId: "",
  conversationId: "",
  pendingRawFiles: [],
  jsZipPromise: null,
  pdfjsPromise: null,
  busy: {
    active: false,
    showOverlay: false,
    label: "",
    detail: "",
    progress: null,
    steps: [],
  },
};

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T | null;

function requireElement<T extends HTMLElement>(id: string) {
  const element = $<T>(id);
  if (!element) throw new Error(`Missing required element #${id}.`);
  return element;
}

function requireQuery<T extends Element>(selector: string) {
  const element = document.querySelector(selector) as T | null;
  if (!element) throw new Error(`Missing required element ${selector}.`);
  return element;
}

export function initializeLocalKnowledgeApp() {
  if (isInitialized) return;

  els = {
    backendUrl: requireElement<HTMLInputElement>("backendUrlInput"),
    tenantId: requireElement<HTMLInputElement>("tenantIdInput"),
    token: requireElement<HTMLTextAreaElement>("tokenInput"),
    responseModel: requireElement<HTMLInputElement>("responseModelInput"),
    maxChunks: requireElement<HTMLInputElement>("maxChunksInput"),
    scoreThreshold: requireElement<HTMLInputElement>("scoreThresholdInput"),
    checkAuth: requireElement<HTMLButtonElement>("checkAuthButton"),
    refreshKnowledge: requireElement<HTMLButtonElement>("refreshKnowledgeButton"),
    createKnowledge: requireElement<HTMLButtonElement>("createKnowledgeButton"),
    knowledgeName: requireElement<HTMLInputElement>("knowledgeNameInput"),
    knowledgeDescription: requireElement<HTMLInputElement>("knowledgeDescriptionInput"),
    visibility: requireElement<HTMLSelectElement>("visibilityInput"),
    divisionId: requireElement<HTMLInputElement>("divisionIdInput"),
    subDivisionId: requireElement<HTMLInputElement>("subDivisionIdInput"),
    shell: requireQuery<HTMLElement>(".shell"),
    knowledgeList: requireElement<HTMLElement>("knowledgeList"),
    selectedKnowledge: requireElement<HTMLElement>("selectedKnowledge"),
    rawFile: requireElement<HTMLInputElement>("rawFileInput"),
    uploadRaw: requireElement<HTMLButtonElement>("uploadRawButton"),
    uploadRawActions: requireElement<HTMLElement>("uploadRawActions"),
    rawSelectionList: requireElement<HTMLElement>("rawSelectionList"),
    rawSelectionSummary: requireElement<HTMLElement>("rawSelectionSummary"),
    jsonFile: requireElement<HTMLInputElement>("jsonFileInput"),
    startChat: requireElement<HTMLButtonElement>("startChatButton"),
    conversationId: requireElement<HTMLInputElement>("conversationIdInput"),
    activeKnowledge: requireElement<HTMLInputElement>("activeKnowledgeInput"),
    question: requireElement<HTMLTextAreaElement>("questionInput"),
    sendQuestion: requireElement<HTMLButtonElement>("sendQuestionButton"),
    chatOutput: requireElement<HTMLElement>("chatOutput"),
    log: requireElement<HTMLPreElement>("logOutput"),
    clearLog: requireElement<HTMLButtonElement>("clearLogButton"),
    busyOverlay: requireElement<HTMLElement>("busyOverlay"),
    busyTitle: requireElement<HTMLElement>("busyTitle"),
    busyDetail: requireElement<HTMLElement>("busyDetail"),
    busyProgress: requireElement<HTMLElement>("busyProgress"),
    busyProgressLabel: requireElement<HTMLElement>("busyProgressLabel"),
    busyProgressValue: requireElement<HTMLElement>("busyProgressValue"),
    busyProgressBar: requireElement<HTMLElement>("busyProgressBar"),
    busySteps: requireElement<HTMLElement>("busySteps"),
  };

  isInitialized = true;
  loadSettings();
  bindEvents();
  render();
  renderBusyState();
  void initializeApp();
}

async function initializeApp() {
  if (!hasStoredConnectionSettings()) return;
  await run("Loading knowledge bases", loadKnowledgeBases, { steps: LOAD_KB_STEPS });
}

function bindEvents() {
  [els.backendUrl, els.tenantId, els.token, els.responseModel, els.maxChunks, els.scoreThreshold]
    .forEach((el) => el.addEventListener("change", saveSettings));

  els.checkAuth.addEventListener("click", () => run("Checking auth", checkAuth, {
    steps: [{ id: "auth", label: "Checking connection" }],
  }));
  els.refreshKnowledge.addEventListener("click", () => run("Loading knowledge bases", loadKnowledgeBases, {
    steps: LOAD_KB_STEPS,
  }));
  els.createKnowledge.addEventListener("click", () => run("Creating knowledge base", createKnowledgeBase, {
    steps: CREATE_KB_STEPS,
  }));
  els.rawFile.addEventListener("change", handleRawFileSelection);
  els.uploadRaw.addEventListener("click", () => run("Creating knowledge base content", () => processRawFiles(state.pendingRawFiles), {
    overlay: true,
    steps: RAW_FILE_STEPS,
  }));
  els.jsonFile.addEventListener("change", () => run("Uploading chunks JSON", () => uploadGeneratedJsonFiles(els.jsonFile.files), {
    overlay: true,
    steps: GENERATED_JSON_STEPS,
  }));
  els.startChat.addEventListener("click", () => run("Starting chat", startChat, {
    steps: START_CHAT_STEPS,
  }));
  els.sendQuestion.addEventListener("click", () => run("Sending question", sendQuestion, {
    steps: SEND_QUESTION_STEPS,
  }));
  els.clearLog.addEventListener("click", () => {
    els.log.textContent = "";
  });
}

async function run(label: string, fn: () => Promise<void> | void, options: RunOptions = {}) {
  setBusy(true, { label, steps: options.steps || [] });
  log(`${label}...`);
  try {
    await fn();
    log(`${label} complete.`);
  } catch (error) {
    log(error instanceof Error ? error.message : String(error), "error");
  } finally {
    setBusy(false);
  }
}

function cloneBusySteps(steps: StepDefinition[] = []) {
  return steps.map((step) => ({ ...step, status: "pending" as BusyStepStatus, detail: "" }));
}

function setBusy(isBusy: boolean, options: RunOptions & { label?: string } = {}) {
  const steps = cloneBusySteps(options.steps);
  if (steps[0]) steps[0].status = "active";

  state.busy = isBusy
    ? {
      active: true,
      showOverlay: Boolean(options.overlay),
      label: options.label || "Working",
      detail: options.detail || steps[0]?.label || `${options.label || "Working"}...`,
      progress: null,
      steps,
    }
    : {
      active: false,
      showOverlay: false,
      label: "",
      detail: "",
      progress: null,
      steps: [] as BusyStep[],
    };

  document.body.classList.toggle("is-busy", isBusy && state.busy.showOverlay);
  if (els.shell) els.shell.inert = isBusy && state.busy.showOverlay;

  [els.checkAuth, els.refreshKnowledge, els.createKnowledge, els.uploadRaw, els.startChat, els.sendQuestion].forEach((button) => {
    button.disabled = isBusy;
  });

  render();
  renderBusyState();
}

function setBusyStage(stepId: string, detail = "") {
  if (!state.busy.active) return;

  const index = state.busy.steps.findIndex((step) => step.id === stepId);
  if (index === -1) {
    setBusyDetail(detail);
    return;
  }

  state.busy.steps = state.busy.steps.map((step, stepIndex) => ({
    ...step,
    status: stepIndex < index ? "done" : stepIndex === index ? "active" : "pending",
    detail: stepIndex === index && detail ? detail : step.detail,
  }));
  state.busy.detail = detail || state.busy.steps[index].label;
  renderBusyState();
}

function setBusyDetail(detail: string) {
  if (!state.busy.active || !detail) return;
  state.busy.detail = detail;

  const activeStep = state.busy.steps.find((step) => step.status === "active");
  if (activeStep) activeStep.detail = detail;

  renderBusyState();
}

function setBusyProgress(current: number, total: number, label = "") {
  if (!state.busy.active) return;

  const safeTotal = Number(total);
  const safeCurrent = Number(current);
  if (!Number.isFinite(safeTotal) || safeTotal <= 0 || !Number.isFinite(safeCurrent)) {
    state.busy.progress = null;
  } else {
    const boundedCurrent = Math.min(Math.max(safeCurrent, 0), safeTotal);
    state.busy.progress = {
      current: boundedCurrent,
      total: safeTotal,
      label,
    };
  }

  renderBusyState();
}

function renderBusyState() {
  if (!els.busyOverlay) return;

  if (!state.busy.active || !state.busy.showOverlay) {
    els.busyOverlay.hidden = true;
    els.busyOverlay.classList.remove("is-open");
    els.busyTitle.textContent = "Working";
    els.busyDetail.textContent = "Preparing request...";
    els.busyProgress.hidden = true;
    els.busyProgressLabel.textContent = "Progress";
    els.busyProgressValue.textContent = "0%";
    els.busyProgressBar.style.width = "0%";
    els.busySteps.innerHTML = "";
    return;
  }

  els.busyOverlay.hidden = false;
  els.busyOverlay.classList.add("is-open");
  els.busyTitle.textContent = state.busy.label || "Working";
  els.busyDetail.textContent = state.busy.detail || "Preparing request...";
  renderBusyProgress();
  els.busySteps.innerHTML = state.busy.steps.map((step) => `
    <div class="busy-step ${step.status}">
      <div class="busy-step-dot" aria-hidden="true"></div>
      <div>
        <div class="busy-step-label">${escapeHtml(step.label)}</div>
        <div class="busy-step-meta">${escapeHtml(busyStepMeta(step))}</div>
      </div>
    </div>
  `).join("");
}

function renderBusyProgress() {
  const progress = state.busy.progress;
  if (!progress) {
    els.busyProgress.hidden = true;
    els.busyProgressLabel.textContent = "Progress";
    els.busyProgressValue.textContent = "0%";
    els.busyProgressBar.style.width = "0%";
    return;
  }

  const percent = Math.round((progress.current / progress.total) * 100);
  els.busyProgress.hidden = false;
  els.busyProgressLabel.textContent = progress.label || "Progress";
  els.busyProgressValue.textContent = `${percent}%`;
  els.busyProgressBar.style.width = `${percent}%`;
}

function busyStepMeta(step: BusyStep) {
  if (step.detail) return step.detail;
  if (step.status === "done") return "Completed";
  if (step.status === "active") return "In progress";
  return "Waiting";
}

function loadSettings() {
  els.backendUrl.value = localStorage.getItem("lk.backendUrl") || els.backendUrl.value;
  els.tenantId.value = localStorage.getItem("lk.tenantId") || "";
  els.token.value = localStorage.getItem("lk.token") || "";
  els.responseModel.value = localStorage.getItem("lk.responseModel") || els.responseModel.value;
  els.maxChunks.value = localStorage.getItem("lk.maxChunks") || els.maxChunks.value;
  els.scoreThreshold.value = localStorage.getItem("lk.scoreThreshold") || els.scoreThreshold.value;
}

function saveSettings() {
  localStorage.setItem("lk.backendUrl", normalizeOrigin(els.backendUrl.value));
  localStorage.setItem("lk.tenantId", els.tenantId.value.trim());
  localStorage.setItem("lk.token", els.token.value.trim());
  localStorage.setItem("lk.responseModel", els.responseModel.value.trim());
  localStorage.setItem("lk.maxChunks", els.maxChunks.value);
  localStorage.setItem("lk.scoreThreshold", els.scoreThreshold.value);
}

function hasStoredConnectionSettings() {
  return Boolean(
    normalizeOrigin(els.backendUrl.value)
    && els.tenantId.value.trim()
    && els.token.value.trim(),
  );
}

function normalizeOrigin(value) {
  return value.trim().replace(/\/$/, "");
}

function baseUrl() {
  const value = normalizeOrigin(els.backendUrl.value);
  if (!value) throw new Error("Backend URL is required.");
  return value;
}

function tenantId() {
  const value = els.tenantId.value.trim();
  if (!value) throw new Error("Tenant ID is required.");
  return value;
}

function tokenHeader() {
  const token = els.token.value.trim();
  if (!token) throw new Error("Token is required.");
  return token.toLowerCase().startsWith("bearer ") ? token : `Bearer ${token}`;
}

async function apiFetch(path: string, options: ApiFetchOptions = {}): Promise<any> {
  saveSettings();
  const hasJsonBody = options.body !== undefined && !(options.body instanceof FormData);
  const headers = {
    ...(hasJsonBody ? { "Content-Type": "application/json" } : {}),
    Authorization: tokenHeader(),
    ...(options.headers || {}),
  };

  const response = await fetch(`${baseUrl()}${path}`, { ...options, headers });
  const text = await response.text();
  let data = null;
  if (text) {
    try {
      data = JSON.parse(text);
    } catch {
      data = text;
    }
  }

  if (!response.ok) {
    const message = data?.message || data?.error || text || `${response.status} ${response.statusText}`;
    const error = new Error(message) as ApiError;
    error.status = response.status;
    error.data = data;
    throw error;
  }

  return data;
}

async function checkAuth() {
  const data = await apiFetch("/api/v1/auth/check-login", { method: "GET" });
  log(`Auth response: ${JSON.stringify(data)}`);
}

async function loadKnowledgeBases(options: { skipBusyStage?: boolean } = {}) {
  if (!options.skipBusyStage) setBusyStage("load", "Fetching accessible knowledge bases");
  const data = await apiFetch(`/api/beta/knowledge_bases/list?tenant_id=${encodeURIComponent(tenantId())}`);
  state.bases = Array.isArray(data?.data) ? data.data : [];
  if (!state.bases.some((item) => item.id === state.selectedBaseId)) {
    state.selectedBaseId = state.bases[0]?.id || "";
  }
  render();
}

async function createKnowledgeBase() {
  setBusyStage("create", "Sending knowledge base configuration to backend");
  const name = els.knowledgeName.value.trim();
  if (!name) throw new Error("Knowledge base name is required.");

  const body = {
    name,
    description: els.knowledgeDescription.value.trim() || undefined,
    visibility: els.visibility.value,
    division_id: els.divisionId.value.trim() || undefined,
    sub_division_id: els.subDivisionId.value.trim() || undefined,
    embedding_model: EMBEDDING_MODEL,
    dimensions: EMBEDDING_DIMENSIONS,
    metric: "cosine",
    metadata: { created_from: "standalone_local_knowledge_frontend" },
  };

  const data = await apiFetch(`/api/beta/knowledge_bases/create?tenant_id=${encodeURIComponent(tenantId())}`, {
    method: "POST",
    body: JSON.stringify(body),
  });

  const created = data?.data;
  if (created?.id) {
    state.bases = [created, ...state.bases.filter((item) => item.id !== created.id)];
    state.selectedBaseId = created.id;
    els.knowledgeName.value = "";
    els.knowledgeDescription.value = "";
    render();
  }
}

async function deleteKnowledgeBase(id) {
  const selected = state.bases.find((item) => item.id === id);
  if (!selected) throw new Error("Knowledge base not found.");

  setBusyStage("delete", `Deleting ${selected.name}`);
  await deleteKnowledgeBaseRequest(id);

  state.bases = state.bases.filter((item) => item.id !== id);
  if (state.selectedBaseId === id) {
    state.selectedBaseId = "";
    state.conversationId = "";
    els.conversationId.value = "";
  }
  render();

  log(`Deleted knowledge base ${selected.name}.`);
  setBusyStage("refresh", "Refreshing knowledge bases");
  await loadKnowledgeBases({ skipBusyStage: true });
}

async function deleteKnowledgeBaseRequest(id) {
  const encodedId = encodeURIComponent(id);
  const encodedTenantId = encodeURIComponent(tenantId());
  const requests = [
    {
      path: `/api/beta/knowledge_bases/${encodedId}?tenant_id=${encodedTenantId}`,
      options: { method: "DELETE" },
    },
    {
      path: `/api/beta/knowledge_bases/${encodedId}/delete?tenant_id=${encodedTenantId}`,
      options: { method: "POST" },
    },
  ];

  let lastError = null;
  for (const request of requests) {
    try {
      return await apiFetch(request.path, request.options);
    } catch (error) {
      if (!shouldRetryDeleteRequest(error)) throw error;
      lastError = error;
    }
  }

  throw lastError || new Error("Unable to delete knowledge base.");
}

function shouldRetryDeleteRequest(error: ApiError | null | undefined) {
  return error?.status === 404 || error?.status === 405;
}

async function processRawFiles(files?: FileList | File[] | null) {
  const selected = selectedBase();
  if (!selected) throw new Error("Select or create a knowledge base first.");

  const fileList = Array.from(files || []);
  if (fileList.length === 0) return;
  validateRawFileBatch(fileList);
  setBusyProgress(0, fileList.length, `Preparing ${fileList.length} file${fileList.length === 1 ? "" : "s"}`);

  let inserted = 0;
  for (let fileIndex = 0; fileIndex < fileList.length; fileIndex += 1) {
    const file = fileList[fileIndex];
    log(`Reading ${file.name}`);
    setBusyStage("extract", `Reading ${file.name} (${fileIndex + 1}/${fileList.length})`);
    setBusyProgress(fileIndex + 0.08, fileList.length, `Reading ${file.name}`);
    const payload = await buildUploadPayload(file, { fileIndex, fileCount: fileList.length });

    setBusyStage("upload", `Uploading ${payload.chunks.length.toLocaleString()} chunks from ${file.name}`);
    setBusyProgress(fileIndex + 0.92, fileList.length, `Uploading ${file.name}`);
    const data = await apiFetch(`/api/beta/knowledge_bases/${selected.id}/chunks?tenant_id=${encodeURIComponent(tenantId())}`, {
      method: "POST",
      body: JSON.stringify(payload),
    });
    inserted += Number(data?.data?.inserted || 0);
  }

  els.rawFile.value = "";
  state.pendingRawFiles = [];
  log(`Uploaded ${inserted} chunks.`);
  setBusyStage("refresh", "Refreshing knowledge base details");
  setBusyProgress(fileList.length, fileList.length, "Refreshing knowledge base details");
  await loadKnowledgeBases({ skipBusyStage: true });
  logKnowledgeSummary(selected.id, "Knowledge base summary after upload");
  render();
}

async function uploadGeneratedJsonFiles(files?: FileList | File[] | null) {
  const selected = selectedBase();
  if (!selected) throw new Error("Select or create a knowledge base first.");

  const fileList = Array.from(files || []);
  if (fileList.length === 0) return;

  let inserted = 0;
  for (let fileIndex = 0; fileIndex < fileList.length; fileIndex += 1) {
    const file = fileList[fileIndex];
    setBusyStage("validate", `Reading ${file.name} (${fileIndex + 1}/${fileList.length})`);
    if (!file.name.toLowerCase().endsWith(".json")) throw new Error("Only .json files are supported.");
    const body = JSON.parse(await file.text());
    validateUploadPayload(body);
    setBusyStage("upload", `Uploading ${body.chunks.length.toLocaleString()} chunks from ${file.name}`);
    const data = await apiFetch(`/api/beta/knowledge_bases/${selected.id}/chunks?tenant_id=${encodeURIComponent(tenantId())}`, {
      method: "POST",
      body: JSON.stringify(body),
    });
    inserted += Number(data?.data?.inserted || 0);
  }

  els.jsonFile.value = "";
  log(`Uploaded ${inserted} chunks from JSON document.`);
  setBusyStage("refresh", "Refreshing knowledge base details");
  await loadKnowledgeBases({ skipBusyStage: true });
  logKnowledgeSummary(selected.id, "Knowledge base summary after JSON upload");
}

async function startChat() {
  setBusyStage("conversation", "Creating a response conversation");
  const selected = selectedBase();
  if (!selected) throw new Error("Select a knowledge base first.");

  const body = {
    name: `Knowledge: ${selected.name}`,
    description: selected.description || "",
    tools: buildConversationTools(selected),
    local_knowledge: buildLocalKnowledge(selected),
  };
  logConversationRequest(body);

  const data = await apiFetch(`/api/beta/openai/azure/responseAPI/conversations/create?tenant_id=${encodeURIComponent(tenantId())}&is_internal_data_tenant=false&is_public=false`, {
    method: "POST",
    body: JSON.stringify(body),
  });

  state.conversationId = data?.id || data?.data?.id || "";
  els.conversationId.value = state.conversationId;
  log(`Conversation created: ${state.conversationId || "no id returned"}`);
  render();
}

async function sendQuestion() {
  const selected = selectedBase();
  if (!selected) throw new Error("Select a knowledge base first.");

  const question = els.question.value.trim();
  if (!question) throw new Error("Question is required.");

  const conversationId = els.conversationId.value.trim();
  if (!conversationId) throw new Error("Start chat first, or paste a conversation ID.");

  const body = {
    input: buildUserInput(question),
    model: els.responseModel.value.trim() || "gpt-4.1",
    local_knowledge: buildLocalKnowledge(selected),
  };
  logResponseRequest(body, conversationId);

  setBusyStage("response", "Sending question and waiting for the model response");
  const data = await apiFetch(`/api/beta/openai/azure/responseAPI/responses/conversations/${conversationId}/create?tenant_id=${encodeURIComponent(tenantId())}`, {
    method: "POST",
    body: JSON.stringify(body),
  });

  const response = data?.data || data;
  logResponseDetails(response);
  const answer = response?.output_text || extractOutputText(response) || JSON.stringify(response, null, 2);
  if (looksLikeMissingKnowledgeAnswer(answer)) {
    log("Warning: the model answered as if no knowledge-base context was retrieved. Check the selected KB id, reduce the score threshold, and verify the backend has finished indexing the uploaded chunks.", "warn");
  }
  appendChat(question, answer);
  els.question.value = "";
}

async function buildUploadPayload(file: File, progress: { fileIndex: number; fileCount: number } = { fileIndex: 0, fileCount: 1 }) {
  const text = await readFileAsText(file);
  setBusyStage("chunk", `Chunking ${file.name}`);
  setBusyProgress(progress.fileIndex + 0.2, progress.fileCount, `Chunking ${file.name}`);
  const chunks = chunkText(text);
  if (chunks.length === 0) throw new Error(`No readable text found in ${file.name}.`);
  setBusyProgress(progress.fileIndex + 0.72, progress.fileCount, `Prepared ${chunks.length} chunks from ${file.name}`);

  return {
    embedding_model: EMBEDDING_MODEL,
    dimensions: EMBEDDING_DIMENSIONS,
    chunks: chunks.map((chunk, index) => ({
      id: `${file.name}#chunk-${index + 1}`,
      text: chunk,
      metadata: {
        filename: file.name,
        file_type: file.type || "unknown",
        chunk_index: index + 1,
        chunk_count: chunks.length,
        generated_in: "browser",
      },
    })),
  };
}

async function readFileAsText(file) {
  const ext = fileExtension(file.name);

  if (ext === "json" || file.type === "application/json") {
    const raw = await file.text();
    try {
      return jsonToText(JSON.parse(raw));
    } catch {
      return raw;
    }
  }

  if (ext === "csv" || ext === "tsv" || file.type.includes("csv")) {
    const raw = await file.text();
    return csvToText(raw, ext === "tsv");
  }

  if (ext === "pdf" || file.type === "application/pdf") {
    log(`Extracting text from PDF ${file.name}`);
    return extractPdfText(await file.arrayBuffer());
  }

  if (LEGACY_OFFICE_FILE_EXTENSIONS.has(ext)) {
    throw new Error(`Legacy Microsoft Office files (.${ext}) are not supported in-browser yet. Save ${file.name} as .docx, .xlsx, or .pptx and upload that file instead.`);
  }

  if (OFFICE_FILE_EXTENSIONS.has(ext)) {
    log(`Extracting text from Office file ${file.name}`);
    return extractOfficeText(file, ext);
  }

  if (isProbablyTextFile(file, ext)) {
    return readTextFile(file);
  }

  throw new Error(`Unsupported raw file type for ${file.name}. Supported types include text/code files, .md, .txt, .json, .csv, .pdf, .docx, .xlsx, and .pptx.`);
}

function chunkText(text: string, chunkSize = DEFAULT_CHUNK_SIZE, overlap = DEFAULT_OVERLAP) {
  const normalized = text.replace(/\r\n/g, "\n").replace(/\n{3,}/g, "\n\n").trim();
  if (!normalized) return [];

  const paragraphs = normalized.split(/\n\s*\n/g).map((part) => part.trim()).filter(Boolean);
  const chunks = [];
  let current = "";

  for (const paragraph of paragraphs) {
    const candidate = current ? `${current}\n\n${paragraph}` : paragraph;
    if (candidate.length <= chunkSize) {
      current = candidate;
      continue;
    }

    if (current) chunks.push(current);

    if (paragraph.length <= chunkSize) {
      current = paragraph;
      continue;
    }

    const step = Math.max(1, chunkSize - overlap);
    for (let start = 0; start < paragraph.length; start += step) {
      const slice = paragraph.slice(start, start + chunkSize).trim();
      if (slice) chunks.push(slice);
    }
    current = "";
  }

  if (current) chunks.push(current);
  return chunks;
}

function render() {
  const selected = selectedBase();
  els.activeKnowledge.value = selected ? `${selected.name} (${selected.id})` : "";
  const hasPendingRawFiles = state.pendingRawFiles.length > 0;
  els.uploadRaw.disabled = state.busy.active || !hasPendingRawFiles;
  els.uploadRawActions.hidden = !hasPendingRawFiles;
  els.knowledgeList.className = state.bases.length ? "list" : "list empty";
  els.knowledgeList.innerHTML = state.bases.length
    ? state.bases.map((item) => `
        <div class="kb-item ${item.id === state.selectedBaseId ? "active" : ""}">
          <button
            class="kb-select-button"
            data-kb-id="${escapeHtml(item.id)}"
            type="button"
            ${state.busy.active ? "disabled" : ""}
          >
            <div class="kb-row">
              <span class="kb-title">${escapeHtml(item.name)}</span>
              <span class="badge">${escapeHtml(item.visibility)}</span>
            </div>
            <div class="kb-meta">${escapeHtml(item.description || "No description")}</div>
            <div class="kb-meta">${escapeHtml(item.embedding_model)} | ${item.dimensions} dims</div>
          </button>
          <button
            class="kb-delete-button danger-button"
            data-kb-delete-id="${escapeHtml(item.id)}"
            data-kb-name="${escapeHtml(item.name)}"
            type="button"
            ${state.busy.active ? "disabled" : ""}
          >
            Delete
          </button>
        </div>
      `).join("")
    : "No knowledge bases loaded.";

  els.knowledgeList.querySelectorAll<HTMLButtonElement>("[data-kb-id]").forEach((button) => {
    button.addEventListener("click", () => {
      state.selectedBaseId = button.dataset.kbId || "";
      render();
    });
  });

  els.knowledgeList.querySelectorAll<HTMLButtonElement>("[data-kb-delete-id]").forEach((button) => {
    button.addEventListener("click", (event) => {
      event.stopPropagation();
      const id = button.dataset.kbDeleteId || "";
      const name = button.dataset.kbName || "this knowledge base";
      if (!id) return;
      if (!window.confirm(`Delete knowledge base "${name}"? This cannot be undone.`)) return;
      void run("Deleting knowledge base", () => deleteKnowledgeBase(id), {
        steps: DELETE_KB_STEPS,
      });
    });
  });

  els.selectedKnowledge.innerHTML = selected
    ? renderSelectedKnowledge(selected)
    : "Select or create a knowledge base.";

  renderPendingRawFiles();
}

function renderPendingRawFiles() {
  const files = state.pendingRawFiles;
  const totalBytes = files.reduce((sum, file) => sum + Number(file?.size || 0), 0);

  if (!files.length) {
    els.rawSelectionSummary.textContent = "No files selected.";
    els.rawSelectionList.className = "raw-selection-list empty";
    els.rawSelectionList.textContent = "No files selected.";
    return;
  }

  els.rawSelectionSummary.textContent = `${files.length} files | ${formatBytes(totalBytes)}`;
  els.rawSelectionList.className = "raw-selection-list";
  els.rawSelectionList.innerHTML = files.map((file) => `
    <div class="raw-file-item">
      <span class="raw-file-name">${escapeHtml(file.name)}</span>
      <span class="raw-file-size">${escapeHtml(formatBytes(file.size))}</span>
    </div>
  `).join("");
}

function handleRawFileSelection() {
  const fileList = Array.from(els.rawFile.files || []);
  if (fileList.length === 0) {
    state.pendingRawFiles = [];
    render();
    return;
  }

  try {
    validateRawFileBatch(fileList);
    state.pendingRawFiles = fileList;
    log(`Selected ${fileList.length} files for upload (${formatBytes(fileList.reduce((sum, file) => sum + Number(file?.size || 0), 0))}).`);
  } catch (error) {
    state.pendingRawFiles = [];
    log(error instanceof Error ? error.message : String(error), "error");
  }

  render();
}

function renderSelectedKnowledge(selected: KnowledgeBase) {
  const metadata = normalizeKnowledgeMetadata(selected.metadata);
  const ingestedFiles = Array.isArray(metadata.ingested_files) ? metadata.ingested_files : [];
  const summary = metadata.ingestion_summary && typeof metadata.ingestion_summary === "object"
    ? metadata.ingestion_summary
    : null;

  const fileList = ingestedFiles.length
    ? ingestedFiles
      .slice()
      .sort((a, b) => compareIsoDateDesc(a?.last_uploaded_at, b?.last_uploaded_at))
      .map((file) => renderIngestedFile(file))
      .join("")
    : '<div class="kb-empty-state">No ingested files recorded yet.</div>';

  const summaryLine = summary
    ? `<div class="kb-meta">Files: ${formatCount(summary.total_unique_files)} | Uploads: ${formatCount(summary.total_upload_count)} | Indexed chunks: ${formatCount(summary.total_stored_chunks)}${summary.last_uploaded_at ? ` | Last upload: ${escapeHtml(formatTimestamp(summary.last_uploaded_at))}` : ""}</div>`
    : `<div class="kb-meta">Files: ${ingestedFiles.length}</div>`;

  return `
    <strong>${escapeHtml(selected.name)}</strong>
    <div class="kb-meta">ID: ${escapeHtml(selected.id)}</div>
    <div class="kb-meta">Visibility: ${escapeHtml(selected.visibility)}</div>
    <div class="kb-meta">Model: ${escapeHtml(selected.embedding_model)} (${selected.dimensions})</div>
    ${summaryLine}
    <div class="kb-file-section">
      <div class="kb-file-heading">Ingested Files</div>
      <div class="kb-file-list">${fileList}</div>
    </div>
  `;
}

function renderIngestedFile(file: any) {
  const filename = file?.filename || file?.file_key || "Unknown file";
  const fileType = file?.file_type || "unknown";
  const generatedIn = file?.generated_in || "unknown";
  const storedChunkCount = formatCount(file?.stored_chunk_count);
  const uploadCount = formatCount(file?.upload_count);
  const declaredChunkCount = formatCount(file?.last_declared_chunk_count);
  const firstUploadedAt = file?.first_uploaded_at ? formatTimestamp(file.first_uploaded_at) : "";
  const lastUploadedAt = file?.last_uploaded_at ? formatTimestamp(file.last_uploaded_at) : "";

  return `
    <div class="kb-file-item">
      <div class="kb-file-row">
        <span class="kb-file-name">${escapeHtml(filename)}</span>
        <span class="badge">${escapeHtml(fileType)}</span>
      </div>
      <div class="kb-meta">Indexed chunks: ${storedChunkCount} | Last declared chunks: ${declaredChunkCount} | Uploads: ${uploadCount}</div>
      <div class="kb-meta">Source: ${escapeHtml(generatedIn)}${firstUploadedAt ? ` | First upload: ${escapeHtml(firstUploadedAt)}` : ""}${lastUploadedAt ? ` | Last upload: ${escapeHtml(lastUploadedAt)}` : ""}</div>
    </div>
  `;
}

function normalizeKnowledgeMetadata(metadata: any): any {
  if (!metadata) return {};
  let normalized = {};
  if (typeof metadata === "string") {
    try {
      const parsed = JSON.parse(metadata);
      normalized = parsed && typeof parsed === "object" ? parsed : {};
    } catch {
      return {};
    }
  } else {
    normalized = typeof metadata === "object" ? metadata : {};
  }

  if ("chunk_storage" in normalized) {
    const { chunk_storage, ...rest } = normalized;
    return rest;
  }

  return normalized;
}

function compareIsoDateDesc(a: string, b: string) {
  const aTime = Date.parse(a || "");
  const bTime = Date.parse(b || "");
  if (Number.isNaN(aTime) && Number.isNaN(bTime)) return 0;
  if (Number.isNaN(aTime)) return 1;
  if (Number.isNaN(bTime)) return -1;
  return bTime - aTime;
}

function formatCount(value: unknown) {
  const number = Number(value);
  return Number.isFinite(number) ? number.toLocaleString() : "0";
}

function formatBytes(value: unknown) {
  const number = Number(value);
  if (!Number.isFinite(number) || number <= 0) return "0 B";

  const units = ["B", "KB", "MB", "GB"];
  const exponent = Math.min(Math.floor(Math.log(number) / Math.log(1024)), units.length - 1);
  const scaled = number / (1024 ** exponent);
  const digits = scaled >= 100 || exponent === 0 ? 0 : scaled >= 10 ? 1 : 2;
  return `${scaled.toFixed(digits)} ${units[exponent]}`;
}

function formatTimestamp(value: unknown) {
  const date = new Date(String(value ?? ""));
  return Number.isNaN(date.getTime()) ? String(value) : date.toLocaleString();
}

function selectedBase(): KnowledgeBase | null {
  return state.bases.find((item) => item.id === state.selectedBaseId) || null;
}

function validateUploadPayload(payload: any) {
  if (!payload || typeof payload !== "object") throw new Error("Invalid chunks JSON document.");
  if (typeof payload.embedding_model !== "string" || !payload.embedding_model.trim()) {
    throw new Error("JSON embedding_model is required.");
  }
  if (!Number.isInteger(payload.dimensions) || payload.dimensions <= 0) {
    throw new Error("JSON dimensions must be a positive integer.");
  }
  if (!Array.isArray(payload.chunks) || payload.chunks.length === 0) throw new Error("JSON chunks cannot be empty.");
  payload.chunks.forEach((chunk, index) => {
    if (!chunk || typeof chunk !== "object") throw new Error(`Chunk ${index + 1} must be an object.`);
    if (typeof chunk.text !== "string" || !chunk.text.trim()) throw new Error(`Chunk ${index + 1} text is required.`);
    if (chunk.embedding !== undefined) {
      if (!Array.isArray(chunk.embedding) || chunk.embedding.some((value) => !Number.isFinite(value))) {
        throw new Error(`Chunk ${index + 1} embedding must be an array of numbers when provided.`);
      }
      if (chunk.embedding.length !== payload.dimensions) {
        throw new Error(`Chunk ${index + 1} embedding length must match dimensions (${payload.dimensions}).`);
      }
    }
  });
}

function validateRawFileBatch(files: File[]) {
  const totalBytes = files.reduce((sum, file) => sum + Number(file?.size || 0), 0);
  if (totalBytes <= MAX_RAW_UPLOAD_TOTAL_BYTES) return;

  els.rawFile.value = "";
  throw new Error(
    `Raw upload batches are limited to ${formatBytes(MAX_RAW_UPLOAD_TOTAL_BYTES)} total to keep browser-side extraction responsive. `
    + `You selected ${formatBytes(totalBytes)} across ${files.length} files. Split the upload into smaller batches.`
  );
}

function jsonToText(value: any, prefix = "") {
  if (value === null || value === undefined) return "";
  if (["string", "number", "boolean"].includes(typeof value)) return `${prefix}${String(value)}`;
  if (Array.isArray(value)) {
    return value.map((item, index) => jsonToText(item, `${prefix}[${index}] `)).filter(Boolean).join("\n");
  }
  if (typeof value === "object") {
    return Object.entries(value).map(([key, item]) => jsonToText(item, `${prefix}${key}: `)).filter(Boolean).join("\n");
  }
  return "";
}

function csvToText(raw: string, isTsv = false) {
  const lines = raw.split(/\r?\n/).filter((line) => line.trim());
  if (lines.length <= 1) return raw;
  const headers = splitDelimitedLine(lines[0], isTsv ? "\t" : ",");
  return lines.slice(1).map((line, rowIndex) => {
    const cells = splitDelimitedLine(line, isTsv ? "\t" : ",");
    return `Row ${rowIndex + 1}\n${headers.map((header, index) => `${header || `Column ${index + 1}`}: ${cells[index] || ""}`).join("\n")}`;
  }).join("\n\n");
}

function splitDelimitedLine(line: string, delimiter = ",") {
  const cells = [];
  let current = "";
  let quoted = false;

  for (let i = 0; i < line.length; i += 1) {
    const char = line[i];
    const next = line[i + 1];
    if (char === '"' && quoted && next === '"') {
      current += '"';
      i += 1;
      continue;
    }
    if (char === '"') {
      quoted = !quoted;
      continue;
    }
    if (char === delimiter && !quoted) {
      cells.push(current.trim());
      current = "";
      continue;
    }
    current += char;
  }

  cells.push(current.trim());
  return cells;
}

function fileExtension(name: string) {
  return name.includes(".") ? name.split(".").pop()?.toLowerCase() || "" : name.toLowerCase();
}

function isProbablyTextFile(file: File, ext: string) {
  return TEXT_FILE_EXTENSIONS.has(ext)
    || file.type.startsWith("text/")
    || [
      "application/xml",
      "application/javascript",
      "application/x-javascript",
      "application/typescript",
      "application/x-sh",
    ].includes(file.type);
}

async function readTextFile(file: File) {
  const raw = await file.text();
  if (raw.includes("\u0000")) {
    throw new Error(`Could not decode ${file.name} as text.`);
  }
  return raw;
}

async function getPdfjs() {
  if (!state.pdfjsPromise) {
    state.pdfjsPromise = import("pdfjs-dist/build/pdf.min.mjs").then((pdfjs) => {
      pdfjs.GlobalWorkerOptions.workerSrc = PDFJS_WORKER_URL;
      return pdfjs;
    });
  }
  return state.pdfjsPromise;
}

async function getJsZip() {
  if (!state.jsZipPromise) {
    state.jsZipPromise = import("jszip").then((module) => (module as any).default || module);
  }
  return state.jsZipPromise;
}

async function extractPdfText(arrayBuffer: ArrayBuffer) {
  const pdfjs = await getPdfjs();
  const document = await pdfjs.getDocument({
    data: new Uint8Array(arrayBuffer),
    useWorkerFetch: true,
    isEvalSupported: false,
  }).promise;

  const pages = [];
  for (let pageNumber = 1; pageNumber <= document.numPages; pageNumber += 1) {
    const page = await document.getPage(pageNumber);
    const content = await page.getTextContent();
    const text = content.items
      .map((item) => ("str" in item ? item.str : ""))
      .filter(Boolean)
      .join(" ")
      .replace(/\s{2,}/g, " ")
      .trim();
    if (text) pages.push(`Page ${pageNumber}\n${text}`);
  }

  return pages.join("\n\n");
}

async function extractOfficeText(file: File, ext: string) {
  const JSZip = await getJsZip();
  const zip = await JSZip.loadAsync(await file.arrayBuffer());

  if (ext === "docx" || ext === "docm") return extractDocxText(zip);
  if (ext === "xlsx" || ext === "xlsm") return extractXlsxText(zip);
  if (ext === "pptx" || ext === "pptm") return extractPptxText(zip);

  throw new Error(`Unsupported Office file type: .${ext}`);
}

async function extractDocxText(zip: any) {
  const parts = zip.file(/^(word\/document|word\/header\d+|word\/footer\d+|word\/footnotes|word\/endnotes)\.xml$/i)
    .map((entry) => entry.name)
    .sort();

  const content = [];
  for (const path of parts) {
    const xml = await zip.file(path).async("string");
    const text = extractWordprocessingXmlText(xml);
    if (text) content.push(text);
  }

  return content.join("\n\n");
}

async function extractPptxText(zip: any) {
  const slides = zip.file(/^ppt\/slides\/slide\d+\.xml$/i)
    .map((entry) => entry.name)
    .sort(compareNumberedPaths);

  const content = [];
  for (let index = 0; index < slides.length; index += 1) {
    const xml = await zip.file(slides[index]).async("string");
    const text = extractPresentationXmlText(xml);
    if (text) content.push(`Slide ${index + 1}\n${text}`);
  }

  return content.join("\n\n");
}

async function extractXlsxText(zip: any) {
  const sharedStrings = await extractSharedStrings(zip);
  const sheets = mergeSheets(await extractWorkbookSheets(zip), listWorksheetEntries(zip));
  const content = [];

  for (const sheet of sheets) {
    const entry = zip.file(sheet.path);
    if (!entry) continue;
    const xml = await entry.async("string");
    const text = extractWorksheetXmlText(xml, sharedStrings);
    if (text) content.push(`${sheet.name}\n${text}`);
  }

  return content.join("\n\n");
}

async function extractSharedStrings(zip: any) {
  const entry = zip.file("xl/sharedStrings.xml");
  if (!entry) return [];

  const xml = parseXml(await entry.async("string"));
  return xmlElements(xml, "si").map((node) => extractInlineString(node));
}

async function extractWorkbookSheets(zip: any) {
  const workbookEntry = zip.file("xl/workbook.xml");
  if (!workbookEntry) {
    return listWorksheetEntries(zip);
  }

  const workbookXml = parseXml(await workbookEntry.async("string"));
  const relEntry = zip.file("xl/_rels/workbook.xml.rels");
  const relations = relEntry ? extractWorkbookRelations(parseXml(await relEntry.async("string"))) : new Map();
  const worksheetEntries = listWorksheetEntries(zip);

  return xmlElements(workbookXml, "sheet").map((sheet, index) => {
    const relationId = sheet.getAttribute("r:id") || sheet.getAttributeNS("*", "id") || "";
    const target = relations.get(relationId);
    const resolvedPath = resolveWorkbookTargetPath(target);
    const fallbackPath = worksheetEntries[index]?.path || `xl/worksheets/sheet${index + 1}.xml`;
    return {
      name: sheet.getAttribute("name") || `Sheet ${index + 1}`,
      path: resolvedPath || fallbackPath,
    };
  });
}

function extractWorkbookRelations(xml: Document) {
  return new Map(
    xmlElements(xml, "Relationship").map((node) => [
      node.getAttribute("Id"),
      node.getAttribute("Target"),
    ]),
  );
}

function extractWordprocessingXmlText(xmlText: string) {
  const xml = parseXml(xmlText);
  return xmlElements(xml, "p")
    .map((paragraph) => extractWordParagraph(paragraph))
    .filter(Boolean)
    .join("\n\n");
}

function extractWordParagraph(paragraph: Element) {
  let text = "";
  for (const node of allDescendants(paragraph)) {
    if (node.localName === "t") text += node.textContent || "";
    if (node.localName === "tab") text += "\t";
    if (node.localName === "br" || node.localName === "cr") text += "\n";
  }
  return text.trim();
}

function extractPresentationXmlText(xmlText: string) {
  const xml = parseXml(xmlText);
  return xmlElements(xml, "p")
    .map((paragraph) => {
      let text = "";
      for (const node of allDescendants(paragraph)) {
        if (node.localName === "t") text += node.textContent || "";
        if (node.localName === "br") text += "\n";
      }
      return text.trim();
    })
    .filter(Boolean)
    .join("\n\n");
}

function extractWorksheetXmlText(xmlText: string, sharedStrings: string[]) {
  const xml = parseXml(xmlText);
  return xmlElements(xml, "row")
    .map((row) => {
      const rowIndex = row.getAttribute("r") || "";
      const cells = xmlElements(row, "c")
        .map((cell) => {
          const ref = cell.getAttribute("r") || "";
          const column = ref.replace(/[0-9]/g, "") || "?";
          const value = extractWorksheetCellValue(cell, sharedStrings);
          return value ? `${column}: ${value}` : "";
        })
        .filter(Boolean);

      return cells.length ? `Row ${rowIndex || "?"}\n${cells.join("\n")}` : "";
    })
    .filter(Boolean)
    .join("\n\n");
}

function extractWorksheetCellValue(cell: Element, sharedStrings: string[]) {
  const type = cell.getAttribute("t") || "";

  if (type === "inlineStr") {
    const inline = xmlElements(cell, "is")[0];
    return inline ? extractInlineString(inline) : "";
  }

  const valueNode = xmlElements(cell, "v")[0];
  const formulaNode = xmlElements(cell, "f")[0];
  const rawValue = valueNode?.textContent?.trim() || formulaNode?.textContent?.trim() || "";
  if (!rawValue) return "";

  if (type === "s") {
    const index = Number(rawValue);
    return Number.isInteger(index) ? sharedStrings[index] || "" : "";
  }

  if (type === "b") return rawValue === "1" ? "TRUE" : "FALSE";
  return rawValue;
}

function extractInlineString(node: Element) {
  return xmlElements(node, "t")
    .map((item) => item.textContent || "")
    .join("")
    .trim();
}

function parseXml(xmlText: string) {
  return new DOMParser().parseFromString(xmlText, "application/xml");
}

function xmlElements(root: Document | Element, localName: string): Element[] {
  return Array.from(root.getElementsByTagNameNS("*", localName));
}

function compareNumberedPaths(a: string, b: string) {
  return extractTrailingNumber(a) - extractTrailingNumber(b) || a.localeCompare(b);
}

function extractTrailingNumber(value: string) {
  const match = value.match(/(\d+)(?=\.xml$)/i);
  return match ? Number(match[1]) : Number.MAX_SAFE_INTEGER;
}

function allDescendants(element: Element): Element[] {
  return Array.from(element.getElementsByTagName("*"));
}

function listWorksheetEntries(zip: any) {
  return zip.file(/^xl\/worksheets\/[^/]+\.xml$/i)
    .map((entry, index) => ({
      name: entry.name.split("/").pop()?.replace(/\.xml$/i, "") || `Sheet ${index + 1}`,
      path: entry.name,
    }))
    .sort((a, b) => compareNumberedPaths(a.path, b.path));
}

function mergeSheets(primarySheets: Array<{ name: string; path: string }>, fallbackSheets: Array<{ name: string; path: string }>) {
  const merged = [];
  const seenPaths = new Set();

  for (const sheet of [...primarySheets, ...fallbackSheets]) {
    if (!sheet?.path || seenPaths.has(sheet.path)) continue;
    seenPaths.add(sheet.path);
    merged.push(sheet);
  }

  return merged;
}

function normalizeZipPath(value: string) {
  const parts = [];
  for (const part of value.replace(/\\/g, "/").split("/")) {
    if (!part || part === ".") continue;
    if (part === "..") {
      parts.pop();
      continue;
    }
    parts.push(part);
  }
  return parts.join("/");
}

function resolveWorkbookTargetPath(target: string) {
  if (!target) return "";
  const normalized = normalizeZipPath(target);
  if (!normalized) return "";
  return normalized.startsWith("xl/") ? normalized : normalizeZipPath(`xl/${normalized}`);
}

function buildLocalKnowledge(selected: KnowledgeBase) {
  const localKnowledge: Record<string, any> = {
    knowledge_base_ids: [selected.id],
  };
  const maxChunks = numberOrUndefined(els.maxChunks.value);
  const scoreThreshold = numberOrUndefined(els.scoreThreshold.value);
  if (maxChunks !== undefined) localKnowledge.max_chunks = maxChunks;
  if (scoreThreshold !== undefined) localKnowledge.score_threshold = scoreThreshold;
  return localKnowledge;
}

function buildConversationTools(selected: KnowledgeBase | null) {
  if (selected?.id) return [];
  return defaultConversationTools();
}

function defaultConversationTools() {
  return [];
}

function buildUserInput(question: string) {
  return {
    role: "user",
    type: "message",
    content: question,
  };
}

function logConversationRequest(body: any) {
  const localKnowledge = body?.local_knowledge || {};
  log(
    `Conversation payload: kb_ids=${joinIds(localKnowledge.knowledge_base_ids)}`
    + ` tools=${Array.isArray(body?.tools) ? body.tools.length : "invalid"}`
    + ` max_chunks=${formatOptionalNumber(localKnowledge.max_chunks)}`
    + ` score_threshold=${formatOptionalNumber(localKnowledge.score_threshold)}`
  );
}

function logResponseRequest(body: any, conversationId: string) {
  const localKnowledge = body?.local_knowledge || {};
  log(
    `Response payload: conversation_id=${conversationId}`
    + ` model=${body?.model || "unknown"}`
    + ` kb_ids=${joinIds(localKnowledge.knowledge_base_ids)}`
    + ` max_chunks=${formatOptionalNumber(localKnowledge.max_chunks)}`
    + ` score_threshold=${formatOptionalNumber(localKnowledge.score_threshold)}`
    + ` question="${compactText(extractInputText(body?.input), 180)}"`
  );
}

function logResponseDetails(response: any) {
  const usage = response?.usage;
  const outputCount = Array.isArray(response?.output) ? response.output.length : 0;
  const annotations = collectOutputAnnotations(response);
  log(
    `Response result: status=${response?.status || "unknown"}`
    + ` output_items=${outputCount}`
    + (usage ? ` tokens=${usage.total_tokens ?? "?"} (in=${usage.input_tokens ?? "?"}, out=${usage.output_tokens ?? "?"})` : "")
  );
  if (annotations.length > 0) {
    log(`Response annotations: ${annotations.slice(0, 5).join(", ")}`);
  } else {
    log("Response annotations: none");
  }
}

function logKnowledgeSummary(baseId: string, label: string) {
  const knowledgeBase = state.bases.find((item) => item.id === baseId);
  if (!knowledgeBase) return;

  const metadata = normalizeKnowledgeMetadata(knowledgeBase.metadata);
  const summary = metadata?.ingestion_summary && typeof metadata.ingestion_summary === "object"
    ? metadata.ingestion_summary
    : null;
  if (!summary) {
    log(`${label}: no ingestion summary returned by backend yet.`);
    return;
  }

  log(
    `${label}: files=${formatCount(summary.total_unique_files)}`
    + ` uploads=${formatCount(summary.total_upload_count)}`
    + ` indexed_chunks=${formatCount(summary.total_stored_chunks)}`
    + (summary.last_uploaded_at ? ` last_upload=${formatTimestamp(summary.last_uploaded_at)}` : "")
  );
}

function extractOutputText(response: any) {
  if (!Array.isArray(response?.output)) return "";
  return response.output
    .flatMap((item) => Array.isArray(item?.content) ? item.content : [])
    .filter((content) => content?.type === "output_text" && typeof content.text === "string")
    .map((content) => content.text)
    .join("\n");
}

function appendChat(question: string, answer: string) {
  const block = document.createElement("div");
  block.innerHTML = `
    <p><strong>You:</strong> ${escapeHtml(question)}</p>
    <p><strong>Assistant:</strong></p>
    <pre>${escapeHtml(answer)}</pre>
  `;
  els.chatOutput.prepend(block);
}

function numberOrUndefined(value: string) {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : undefined;
}

function extractInputText(input: any): string {
  if (typeof input === "string") return input;
  if (typeof input?.content === "string") return input.content;
  const items = Array.isArray(input) ? input : [input];

  return items
    .flatMap((item) => Array.isArray(item?.content) ? item.content : [item?.content])
    .map((content) => {
      if (typeof content === "string") return content;
      if (content?.type === "input_text" && typeof content.text === "string") return content.text;
      return "";
    })
    .filter(Boolean)
    .join("\n");
}

function collectOutputAnnotations(response: any) {
  if (!Array.isArray(response?.output)) return [];

  return response.output
    .flatMap((item) => Array.isArray(item?.content) ? item.content : [])
    .flatMap((content) => Array.isArray(content?.annotations) ? content.annotations : [])
    .map((annotation) => annotation?.type || "unknown");
}

function looksLikeMissingKnowledgeAnswer(answer: string) {
  const normalized = answer.toLowerCase();
  return normalized.includes("upload or paste")
    || normalized.includes("provide the content")
    || normalized.includes("contents of the knowledge base")
    || normalized.includes("knowledge base (kb)");
}

function compactText(value: string, maxLength = 120) {
  const singleLine = value.replace(/\s+/g, " ").trim();
  if (singleLine.length <= maxLength) return singleLine;
  return `${singleLine.slice(0, Math.max(0, maxLength - 3))}...`;
}

function formatOptionalNumber(value: unknown) {
  return value === undefined || value === null || value === "" ? "default" : String(value);
}

function joinIds(value: unknown) {
  return Array.isArray(value) && value.length > 0 ? value.join(",") : "none";
}

function log(message: string, level = "info") {
  const timestamp = new Date().toLocaleTimeString();
  const line = `[${timestamp}] ${message}`;
  els.log.textContent += `${line}\n`;
  els.log.scrollTop = els.log.scrollHeight;
  if (state.busy.active) setBusyDetail(message);
  if (level === "error") console.error(message);
  if (level === "warn") console.warn(message);
}

function escapeHtml(value: unknown) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}
