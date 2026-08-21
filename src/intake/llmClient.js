import { INGESTION_API_URL, INGESTION_API_KEY } from "./config.js";
import * as XLSX from "xlsx";

const STRING_FIELDS = [
  "client",
  "broker",
  "requestType",
  "planYear",
  "dueDate",
  "businessLine",
  "opportunityType",
  "product",
  "primaryWorkType",
  "networkAdequacyScope",
  "classificationConfidence",
  "questionCountRationale",
];
const LIST_FIELDS = ["responseAreas", "complianceTopics", "requiredAttachments", "missingInformation", "classificationEvidence", "evidence"];
const INT_FIELDS = ["literalQuestionMarks", "estimatedResponseItems", "questionVolume"];
const MARKET_ALIASES = [
  ["California", /\b(california|kpca|ca large|ca strategic|covered ca)\b/i],
  ["Colorado", /\b(colorado|kpco|\bco\b)\b/i],
  ["Georgia", /\b(georgia|kpga|\bga\b)\b/i],
  ["Hawaii", /\b(hawaii|kphi|\bhi\b)\b/i],
  ["Mid-Atlantic", /\b(mid[- ]atlantic(?: states| region)?|mas|kpmas|maryland|virginia|district of columbia)\b/i],
  ["Northwest", /\b(northwest|kpnw|oregon|portland)\b/i],
  ["Washington", /\b(washington|kpwa|\bwa\b)\b/i],
  ["Multi-State", /\b(multi[- ]state|multi[- ]market|multiple markets)\b/i],
  ["National Accounts", /\b(national accounts|\bna\b|kpna)\b/i],
  ["FEHB", /\bfehb|federal employee health benefit/i],
  ["KPOJ", /\bkpoj|kaiser permanente on the job|occupational health|occ health/i],
];
const PRODUCT_PATTERN = /\b(fully insured|full insured|self[- ]funded|self[- ]insured|medical|dental|vision|hmo|ppo|aso|tpa|kpic|premium)\b/i;

function flattenStrings(value) {
  if (Array.isArray(value)) return value.flatMap(flattenStrings);
  if (value && typeof value === "object") return Object.values(value).flatMap(flattenStrings);
  return value == null ? [] : [String(value)];
}

function cleanList(value) {
  return flattenStrings(value)
    .flatMap((item) => item.split(/\s*(?:,|;|\||\/|\n|\r|\band\b)\s*/i))
    .map((item) => item.trim())
    .filter(Boolean);
}

function coerceString(value) {
  const parts = cleanList(value);
  return parts.length ? parts.join("; ") : "Not detected";
}

function normalizeExtractedMarkets(value) {
  return [...new Set(cleanList(value).flatMap((item) => {
    if (PRODUCT_PATTERN.test(item)) return [];
    const match = MARKET_ALIASES.find(([, pattern]) => pattern.test(item));
    return match ? [match[0]] : [];
  }))];
}

function normalizeExtractedProfile(profile = {}) {
  const normalized = { ...profile };
  const rawMarketValues = cleanList(profile.markets);
  const productFromMarket = rawMarketValues.find((item) => PRODUCT_PATTERN.test(item));
  normalized.markets = normalizeExtractedMarkets(profile.markets);
  STRING_FIELDS.forEach((field) => {
    normalized[field] = coerceString(normalized[field]);
  });
  if (productFromMarket && normalized.product === "Not detected") normalized.product = productFromMarket;
  LIST_FIELDS.forEach((field) => {
    normalized[field] = cleanList(normalized[field]);
  });
  INT_FIELDS.forEach((field) => {
    const value = Number(normalized[field]);
    normalized[field] = Number.isFinite(value) && value > 0 ? value : 0;
  });
  return normalized;
}
function endpointCandidates(url) {
  const candidates = [url];
  try {
    const parsed = new URL(url);
    const path = parsed.pathname;
    const base = `https://cmatwebapi-d4axezcbbtd6fvb9.canadacentral-01.azurewebsites.net${path}`;
    candidates.push(base);
    candidates.push(`http://127.0.0.1:8000${path}`);
    candidates.push(`http://localhost:8000${path}`);
    candidates.push(`http://127.0.0.1:8000${path.replace(/\/extract-profile\/?$/, "/export-qa-excel")}`);
    candidates.push(`http://localhost:8000${path.replace(/\/extract-profile\/?$/, "/export-qa-excel")}`);
  } catch {
    // Keep original URL only.
  }
  return [...new Set(candidates)];
}

async function fetchWithFallback(url, options) {
  let lastError = null;
  for (const candidate of endpointCandidates(url)) {
    try {
      const response = await fetch(candidate, options);
      if (response.ok) return response;
      lastError = new Error(`${response.status} ${response.statusText}`);
    } catch (err) {
      lastError = err;
    }
  }
  throw lastError || new Error("Backend request failed");
}

function extractErrorDetailFromResponse(response, payload = null) {
  if (payload && typeof payload === "object") {
    return payload.detail || payload.error || "";
  }
  return `${response.status} ${response.statusText}`;
}

async function readSseAnswer(response, { errorLabel = "Stream API failed", onToken } = {}) {
  if (!response.ok) {
    let payload = null;
    try {
      payload = await response.json();
    } catch {
      payload = null;
    }
    throw new Error(`${errorLabel}: ${extractErrorDetailFromResponse(response, payload)}`);
  }

  const reader = response.body?.getReader?.();
  if (!reader) {
    const data = await response.json();
    return data.answer || data.text || "";
  }

  const decoder = new TextDecoder("utf-8");
  let buffer = "";
  let answer = "";
  let done = false;

  while (!done) {
    const { value, done: streamDone } = await reader.read();
    if (streamDone) break;
    buffer += decoder.decode(value, { stream: true });
    const events = buffer.split(/\r?\n\r?\n/);
    buffer = events.pop() || "";

    for (const eventText of events) {
      const lines = eventText.split(/\r?\n/);
      const dataLines = lines
        .map((line) => line.trim())
        .filter((line) => line.startsWith("data:"))
        .map((line) => line.slice(5).trim())
        .filter(Boolean);
      if (!dataLines.length) continue;
      const dataText = dataLines.join("\n");
      if (dataText === "[DONE]") {
        done = true;
        break;
      }
      let payload;
      try {
        payload = JSON.parse(dataText);
      } catch {
        continue;
      }
      if (payload?.error) {
        throw new Error(String(payload.error));
      }
      const token = String(payload?.token || "");
      if (token) {
        answer += token;
        if (typeof onToken === "function") onToken(token);
      }
      if (payload?.done) {
        done = true;
        break;
      }
    }
  }

  return answer;
}

export async function extractWithIngestionApi({ rawText, fileNames, files, provider = "gpt" }) {
  if (!INGESTION_API_URL) throw new Error("VITE_INGESTION_API_URL is not configured");
  const headers = { ...(INGESTION_API_KEY ? { Authorization: `Bearer ${INGESTION_API_KEY}` } : {}) };
  let body;
  if (files?.length) {
    body = new FormData();
    files.forEach((file) => body.append("files", file, file.name));
    body.append("provider", provider);
  } else {
    headers["Content-Type"] = "application/json";
    body = JSON.stringify({ rawText, fileNames, provider });
  }
  const response = await fetchWithFallback(INGESTION_API_URL, { method: "POST", headers, body });
  if (!response.ok) throw new Error(`Ingestion API failed: ${response.status} ${response.statusText}`);
  const data = await response.json();
  const profile = normalizeExtractedProfile(data.profile || data);
  return {
    ...profile,
    rawText: data.rawText || rawText,
    fileNames: data.fileNames || fileNames,
    parserErrors: data.errors || [],
    parserWarnings: data.warnings || [],
  };
}

export async function answerCustomIntakeQuestion({ question, profile, complexity, risks, recommendation, messages = [], provider = "gpt", onToken = null }) {
  if (!INGESTION_API_URL) throw new Error("VITE_INGESTION_API_URL is not configured");
  const chatUrl = INGESTION_API_URL.replace(/\/extract-profile\/?$/, "/chat").replace(/\/extract\/?$/, "/chat");
  const streamUrl = INGESTION_API_URL.replace(/\/extract-profile\/?$/, "/chat-stream").replace(/\/extract\/?$/, "/chat-stream");
  const payload = {
    question,
    profile,
    complexity,
    risks,
    recommendation,
    conversationHistory: messages.slice(-8).map((m) => ({ role: m.role, content: m.content })),
    rawText: profile.rawText || "",
    provider,
  };

  if (typeof onToken === "function") {
    try {
      const streamResponse = await fetchWithFallback(streamUrl, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Accept": "text/event-stream",
          ...(INGESTION_API_KEY ? { Authorization: `Bearer ${INGESTION_API_KEY}` } : {}),
        },
        body: JSON.stringify(payload),
      });
      const streamed = await readSseAnswer(streamResponse, { errorLabel: "Intake stream API failed", onToken });
      if (streamed) return streamed;
    } catch (err) {
      console.warn("Intake streaming unavailable; using non-stream response", err);
    }
  }

  const response = await fetchWithFallback(chatUrl, {
    method: "POST",
    headers: { "Content-Type": "application/json", ...(INGESTION_API_KEY ? { Authorization: `Bearer ${INGESTION_API_KEY}` } : {}) },
    body: JSON.stringify(payload),
  });
  if (!response.ok) throw new Error(`Chat API failed: ${response.status} ${response.statusText}`);
  const data = await response.json();
  return data.answer || data.text || "";
}

export async function parseFilesWithBackend({ files, filePassword = "" }) {
  if (!INGESTION_API_URL) throw new Error("VITE_INGESTION_API_URL is not configured");
  const extractUrl = INGESTION_API_URL.replace(/\/extract-profile\/?$/, "/extract");
  const body = new FormData();
  files.forEach((file) => body.append("files", file, file.name));
  if (String(filePassword || "").trim()) {
    body.append("password", String(filePassword || "").trim());
  }
  const response = await fetchWithFallback(extractUrl, {
    method: "POST",
    headers: { ...(INGESTION_API_KEY ? { Authorization: `Bearer ${INGESTION_API_KEY}` } : {}) },
    body,
  });
  if (!response.ok) {
    let detail = "";
    try {
      const contentType = response.headers.get("content-type") || "";
      if (contentType.includes("application/json")) {
        const data = await response.json();
        detail = data?.detail || data?.error || "";
      } else {
        detail = (await response.text()).trim();
      }
    } catch {
      detail = "";
    }
    const suffix = detail ? `: ${detail}` : `: ${response.status} ${response.statusText}`;
    throw new Error(`Parser API failed${suffix}`);
  }
  return response.json();
}

export async function answerCustomQaQuestion({ question, qaReview, rawText, provider = "gpt", onToken = null }) {
  if (!INGESTION_API_URL) throw new Error("VITE_INGESTION_API_URL is not configured");
  const qaUrl = INGESTION_API_URL.replace(/\/extract-profile\/?$/, "/qa-chat").replace(/\/extract\/?$/, "/qa-chat");
  const qaStreamUrl = INGESTION_API_URL.replace(/\/extract-profile\/?$/, "/qa-chat-stream").replace(/\/extract\/?$/, "/qa-chat-stream");
  const payload = { question, qaReview: qaReview ?? {}, rawText: rawText ?? "", provider };

  if (typeof onToken === "function") {
    try {
      const streamResponse = await fetchWithFallback(qaStreamUrl, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Accept": "text/event-stream",
          ...(INGESTION_API_KEY ? { Authorization: `Bearer ${INGESTION_API_KEY}` } : {}),
        },
        body: JSON.stringify(payload),
      });
      const streamed = await readSseAnswer(streamResponse, { errorLabel: "QA stream API failed", onToken });
      if (streamed) return streamed;
    } catch (err) {
      console.warn("QA streaming unavailable; using non-stream response", err);
    }
  }

  const response = await fetchWithFallback(qaUrl, {
    method: "POST",
    headers: { "Content-Type": "application/json", ...(INGESTION_API_KEY ? { Authorization: `Bearer ${INGESTION_API_KEY}` } : {}) },
    body: JSON.stringify(payload),
  });
  if (!response.ok) throw new Error(`QA chat API failed: ${response.status} ${response.statusText}`);
  const data = await response.json();
  return data.answer || data.text || "";
}

export async function compareQaReviews({ question, preQaReview, currentReview }) {
  if (!INGESTION_API_URL) throw new Error("VITE_INGESTION_API_URL is not configured");
  const url = INGESTION_API_URL
    .replace(/\/extract-profile\/?$/, "/compare")
    .replace(/\/extract\/?$/, "/compare");
  const response = await fetchWithFallback(url, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      ...(INGESTION_API_KEY ? { Authorization: `Bearer ${INGESTION_API_KEY}` } : {}),
    },
    body: JSON.stringify({ question, preQaReview, currentReview }),
  });
  if (!response.ok) throw new Error(`Compare API failed: ${response.status} ${response.statusText}`);
  return response.json();
}

export async function loadQaSessions() {
  if (!INGESTION_API_URL) return {};
  const url = INGESTION_API_URL
    .replace(/\/extract-profile\/?$/, "/qa-sessions")
    .replace(/\/extract\/?$/, "/qa-sessions");
  try {
    const response = await fetchWithFallback(url, {
      method: "GET",
      headers: { ...(INGESTION_API_KEY ? { Authorization: `Bearer ${INGESTION_API_KEY}` } : {}) },
    });
    if (!response.ok) return {};
    return response.json();
  } catch {
    return {};
  }
}

export async function saveQaSession({ filename, sessionData }) {
  if (!INGESTION_API_URL) return;
  const url = INGESTION_API_URL
    .replace(/\/extract-profile\/?$/, "/qa-sessions")
    .replace(/\/extract\/?$/, "/qa-sessions");
  try {
    await fetchWithFallback(url, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        ...(INGESTION_API_KEY ? { Authorization: `Bearer ${INGESTION_API_KEY}` } : {}),
      },
      body: JSON.stringify({ [filename]: sessionData }),
    });
  } catch (err) {
    console.warn("[saveQaSession] failed:", err);
  }
}

export async function deleteQaSession(filename) {
  if (!INGESTION_API_URL || !filename) return false;
  const baseUrl = INGESTION_API_URL
    .replace(/\/extract-profile\/?$/, "/qa-sessions")
    .replace(/\/extract\/?$/, "/qa-sessions");
  const url = `${baseUrl}/${encodeURIComponent(filename)}`;
  try {
    const response = await fetchWithFallback(url, {
      method: "DELETE",
      headers: { ...(INGESTION_API_KEY ? { Authorization: `Bearer ${INGESTION_API_KEY}` } : {}) },
    });
    if (!response.ok) throw new Error(`Delete QA session API failed: ${response.status} ${response.statusText}`);
    const data = await response.json();
    return Boolean(data?.deleted);
  } catch (err) {
    console.warn("[deleteQaSession] failed:", err);
    throw err;
  }
}

export async function addWordComments({ file, comments }) {
  if (!INGESTION_API_URL) throw new Error("VITE_INGESTION_API_URL is not configured");
  const url = INGESTION_API_URL
    .replace(/\/extract-profile\/?$/, "/add-word-comments")
    .replace(/\/extract\/?$/, "/add-word-comments");
  const body = new FormData();
  body.append("file", file, file.name);
  body.append("comments", JSON.stringify(comments));
  const response = await fetchWithFallback(url, {
    method: "POST",
    headers: { ...(INGESTION_API_KEY ? { Authorization: `Bearer ${INGESTION_API_KEY}` } : {}) },
    body,
  });
  if (!response.ok) throw new Error(`Add comments API failed: ${response.status} ${response.statusText}`);
  return response.blob();
}

function normalizeQuestionText(value = "") {
  return String(value || "")
    .replace(/^\s*(?:Q|Question)\s*\d+\s*[:\.)-]?\s*/i, "")
    .replace(/^\s*\d+\s*[:\.)-]?\s*/i, "")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

function buildLocalExcelExport({ file, comments = [] }) {
  return new Promise((resolve, reject) => {
    try {
      const reader = new FileReader();
      reader.onload = () => {
        try {
          const data = new Uint8Array(reader.result);
          const workbook = XLSX.read(data, { type: "array" });
          const preferredSheetName = workbook.SheetNames.find((name) => /^(questionnaire|questions|rfp)$/i.test(name.trim()));
          const targetSheet = preferredSheetName
            ? workbook.Sheets[preferredSheetName]
            : workbook.Sheets[workbook.SheetNames[0]];
          const rows = XLSX.utils.sheet_to_json(targetSheet, { defval: "", raw: false });
          const headers = Object.keys(rows[0] || {});
          const questionKey = headers.find((header) => /question/i.test(String(header))) || headers[0];
          const commentsKey = headers.find((header) => /comment/i.test(String(header)) && !/user/i.test(String(header))) || headers[1] || questionKey;
          const userCommentKey = headers.find((header) => /user/i.test(String(header)) && /comment/i.test(String(header))) || null;

          const worksheet = targetSheet;
          const questionColIndex = XLSX.utils.decode_col(questionKey ? String(questionKey) : "A");
          const commentsColIndex = XLSX.utils.decode_col(commentsKey ? String(commentsKey) : "B");
          const userCommentColIndex = XLSX.utils.decode_col("I");

          const cellRefs = {};
          const dataRows = XLSX.utils.sheet_to_json(worksheet, { header: 1, raw: false });
          const headerRowIndex = dataRows.findIndex((row) => {
            const values = row.map((value) => String(value ?? "").trim().toLowerCase());
            return values.some((value) => value.includes("question"))
              && values.some((value) => value.includes("comment") && !value.includes("user"));
          });
          const firstDataRowIndex = Math.max(headerRowIndex + 1, 13);
          for (let r = 0; r < dataRows.length; r += 1) {
            if (r < firstDataRowIndex) continue;
            const row = dataRows[r];
            const qText = row[questionColIndex] ?? "";
            if (!String(qText).trim()) continue;
            cellRefs[normalizeQuestionText(qText)] = r;
          }

          const commentEntries = Array.isArray(comments) ? comments : [];
          commentEntries.forEach((entry) => {
            const matchText = normalizeQuestionText(entry?.questionText || "");
            const targetRowIndex = cellRefs[matchText];
            if (targetRowIndex == null) return;

            const rowNumber = targetRowIndex + 1;
            const finalAnswer = String(entry?.finalAnswer || "").trim();
            const userComment = String(entry?.userComment || "").trim();
            const status = String(entry?.status || "").trim();

            const commentsCellRef = XLSX.utils.encode_cell({ r: targetRowIndex, c: commentsColIndex });
            const userCellRef = XLSX.utils.encode_cell({ r: targetRowIndex, c: userCommentColIndex });
            const aiReviewCellRef = XLSX.utils.encode_cell({ r: targetRowIndex, c: XLSX.utils.decode_col("J") });

            const existingCommentsCell = worksheet[commentsCellRef] || {};
            worksheet[commentsCellRef] = { ...existingCommentsCell, t: "s", v: finalAnswer };
            const existingUserCell = worksheet[userCellRef] || {};
            worksheet[userCellRef] = { ...existingUserCell, t: "s", v: userComment };
            const existingAiReviewCell = worksheet[aiReviewCellRef] || {};
            worksheet[aiReviewCellRef] = {
              ...existingAiReviewCell,
              t: "s",
              v: String(entry?.aiReview || "").trim(),
            };
            const exportCells = [
              [commentsCellRef, existingCommentsCell],
              [userCellRef, existingUserCell],
              [aiReviewCellRef, existingAiReviewCell],
            ];
            exportCells.forEach(([cellRef, existingCell]) => {
              worksheet[cellRef].s = {
                ...(existingCell.s || {}),
                font: {
                  ...(existingCell.s?.font || {}),
                  color: { rgb: status.trim().toLowerCase() === "suggested" ? "FF0000" : "000000" },
                },
              };
            });
          });

          const outBuffer = XLSX.write(workbook, { bookType: "xlsx", type: "array" });
          resolve(new Blob([outBuffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
        } catch (error) {
          reject(error);
        }
      };
      reader.onerror = () => reject(new Error("Failed to read Excel file for local export"));
      reader.readAsArrayBuffer(file);
    } catch (error) {
      reject(error);
    }
  });
}

export async function exportQaExcel({ file, comments }) {
  if (!INGESTION_API_URL) throw new Error("VITE_INGESTION_API_URL is not configured");
  const url = INGESTION_API_URL
    .replace(/\/extract-profile\/?$/, "/export-qa-excel")
    .replace(/\/extract\/?$/, "/export-qa-excel");
  const body = new FormData();
  body.append("file", file, file.name);
  body.append("comments", JSON.stringify(comments));

  try {
    const response = await fetchWithFallback(url, {
      method: "POST",
      headers: { ...(INGESTION_API_KEY ? { Authorization: `Bearer ${INGESTION_API_KEY}` } : {}) },
      body,
    });
    if (!response.ok) throw new Error(`Export QA Excel API failed: ${response.status} ${response.statusText}`);
    return response.blob();
  } catch (error) {
    console.warn("Excel export backend route unavailable, falling back to local workbook export.", error);
    return buildLocalExcelExport({ file, comments });
  }
}


export async function answerCustomScoringQuestion({
  question,
  scoringReview,
  rawText,
  provider = "gpt",
  sessionId = "",
  conversationHistory = [],
  contextSummary = "",
  onToken = null,
}) {
  if (!INGESTION_API_URL) throw new Error("VITE_INGESTION_API_URL is not configured");
  const scoreUrl = INGESTION_API_URL.replace(/\/extract-profile\/?$/, "/score-chat").replace(/\/extract\/?$/, "/score-chat");
  const scoreStreamUrl = INGESTION_API_URL.replace(/\/extract-profile\/?$/, "/score-chat-stream").replace(/\/extract\/?$/, "/score-chat-stream");
  const payload = {
    question,
    scoringReview: scoringReview ?? {},
    rawText: rawText ?? "",
    provider,
    sessionId: sessionId || "",
    conversationHistory: Array.isArray(conversationHistory) ? conversationHistory : [],
    contextSummary: contextSummary || "",
  };

  if (typeof onToken === "function") {
    try {
      const streamResponse = await fetchWithFallback(scoreStreamUrl, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Accept": "text/event-stream",
          ...(INGESTION_API_KEY ? { Authorization: `Bearer ${INGESTION_API_KEY}` } : {}),
        },
        body: JSON.stringify(payload),
      });
      const streamed = await readSseAnswer(streamResponse, { errorLabel: "Score stream API failed", onToken });
      if (streamed) return streamed;
    } catch (err) {
      console.warn("Scoring streaming unavailable; using non-stream response", err);
    }
  }

  const response = await fetchWithFallback(scoreUrl, {
    method: "POST",
    headers: { "Content-Type": "application/json", ...(INGESTION_API_KEY ? { Authorization: `Bearer ${INGESTION_API_KEY}` } : {}) },
    body: JSON.stringify(payload),
  });
  if (!response.ok) throw new Error(`Score chat API failed: ${response.status} ${response.statusText}`);
  const data = await response.json();
  return data.answer || data.text || "";
}


// Single LLM call scoring all 3 dimensions holistically — more accurate than rule-based pattern matching.
// Returns { dimensions: [{id, label, weight, internalScore, weightedScore, rationale, gaps}], scoredBy: "llm" }
export async function scoreDimensionsWithLLM({ rawText, fileNames = [], provider = "gpt", sessionId = "" }) {
  if (!INGESTION_API_URL) throw new Error("VITE_INGESTION_API_URL is not configured");
  const url = INGESTION_API_URL
    .replace(/\/extract-profile\/?$/, "/score-dimensions")
    .replace(/\/extract\/?$/, "/score-dimensions");
  const response = await fetchWithFallback(url, {
    method: "POST",
    headers: { "Content-Type": "application/json", ...(INGESTION_API_KEY ? { Authorization: `Bearer ${INGESTION_API_KEY}` } : {}) },
    body: JSON.stringify({ rawText: rawText ?? "", fileNames, provider, sessionId: sessionId || "" }),
  });
  if (!response.ok) throw new Error(`Score dimensions API failed: ${response.status} ${response.statusText}`);
  return response.json(); // { dimensions: [...], scoredBy: "llm" }
}


// Score a KP response against a client-provided rubric (criteria + weights).
// Returns { criteria: [{id, label, weight, score, weightedScore, rationale, gaps, financial}], scoredBy: "llm-rubric", rubricName }
export async function scoreWithRubricLLM({
  responseText,
  rubricText,
  fileNames = [],
  rubricFileName = "",
  provider = "gpt",
  sessionId = "",
}) {
  if (!INGESTION_API_URL) throw new Error("VITE_INGESTION_API_URL is not configured");
  const url = INGESTION_API_URL
    .replace(/\/extract-profile\/?$/, "/score-with-rubric")
    .replace(/\/extract\/?$/, "/score-with-rubric");
  const response = await fetchWithFallback(url, {
    method: "POST",
    headers: { "Content-Type": "application/json", ...(INGESTION_API_KEY ? { Authorization: `Bearer ${INGESTION_API_KEY}` } : {}) },
    body: JSON.stringify({
      responseText: responseText ?? "",
      rubricText: rubricText ?? "",
      fileNames,
      rubricFileName,
      provider,
      sessionId: sessionId || "",
    }),
  });
  if (!response.ok) throw new Error(`Score with rubric API failed: ${response.status} ${response.statusText}`);
  return response.json();
}