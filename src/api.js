async function parseResponse(response) {
  const data = await response.json().catch(() => null);
  if (!response.ok) {
    if (data?.error) throw new Error(data.error);
    if (response.status === 413) throw new Error("上传内容超过单次请求容量（413）");
    if (response.status === 504) throw new Error("服务器处理超时（504），请重试");
    throw new Error(`请求失败（${response.status}），请稍后重试`);
  }
  if (!data) throw new Error("服务器返回了无效内容，请刷新后重试");
  return data;
}

const QUOTE_IMAGE_BATCH_BYTES = 1_000_000;

async function attachQuoteImages(jobId, images, onSaved) {
  const encoder = new TextEncoder();
  let batch = [];
  let bytes = '{"images":[]}'.length;
  async function send() {
    if (!batch.length) return;
    const saved = await fetch(`/api/quotes/${jobId}/images?ack=1`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ images: batch }),
    }).then(parseResponse);
    if (saved.ok !== true) throw new Error("服务器未确认图片保存");
    onSaved(batch);
    batch = [];
    bytes = '{"images":[]}'.length;
  }
  for (const item of images) {
    const size = encoder.encode(JSON.stringify(item)).byteLength;
    if (size + '{"images":[]}'.length > QUOTE_IMAGE_BATCH_BYTES) throw new Error("单张图片超过上传容量");
    if (bytes + size + (batch.length ? 1 : 0) > QUOTE_IMAGE_BATCH_BYTES) await send();
    bytes += size + (batch.length ? 1 : 0);
    batch.push(item);
  }
  await send();
}

export const api = {
  overview: () => fetch("/api/overview", { cache: "no-store" }).then(parseResponse),
  searchModels: (query) => fetch(`/api/models/search?q=${encodeURIComponent(query)}`).then(parseResponse),
  searchModelsBatch: (queries, options = {}) => fetch("/api/models/search/batch", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ queries, ...options }),
  }).then(parseResponse),
  confirmMapping: (input, targetInternal, context, extras = {}) => fetch("/api/mappings/confirm", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ input, targetInternal, context, reviewer: "当前用户", oeNos: extras.oeNos || [], ufNos: extras.ufNos || [] }),
  }).then(parseResponse),
  confirmMappingsBatch: (items, context = "型号查询") => fetch("/api/mappings/confirm-batch", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ items, context, reviewer: "当前用户" }),
  }).then(parseResponse),
  reviews: () => fetch("/api/reviews", { cache: "no-store" }).then(parseResponse),
  review: (id, action, reviewer = "当前用户", targetInternal = "", selectedOeNos = [], selectedUfNos = []) => fetch(`/api/reviews/${id}`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ action, reviewer, targetInternal, selectedOeNos, selectedUfNos }),
  }).then(parseResponse),
  previewQuote: (file, pricings) => fetch(`/api/quotes/preview?${new URLSearchParams({ pricings: JSON.stringify(pricings) })}`, {
    method: "POST",
    headers: { "Content-Type": "application/octet-stream", "X-File-Name": encodeURIComponent(file.name) },
    body: file,
  }).then(parseResponse),
  selectQuoteCandidate: (jobId, lineIndex, modelId) => fetch(`/api/quotes/${jobId}/select`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ lineIndex, modelId }),
  }).then(parseResponse),
  confirmQuoteLine: (jobId, lineIndex, targetInternal) => fetch(`/api/quotes/${jobId}/confirm`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ lineIndex, targetInternal, reviewer: "当前用户" }),
  }).then(parseResponse),
  supplementQuote: (jobId, items) => fetch(`/api/quotes/${jobId}/supplement`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ items, reviewer: "当前用户" }),
  }).then(parseResponse),
  attachQuoteImages,
  previewKnowledge: (file, type) => fetch(`/api/knowledge/preview?type=${type}`, {
    method: "POST",
    headers: { "Content-Type": "application/octet-stream", "X-File-Name": encodeURIComponent(file.name) },
    body: file,
  }).then(parseResponse),
  applyKnowledge: (token) => fetch("/api/knowledge/apply", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ token, operator: "当前用户" }),
  }).then(parseResponse),
  importKnowledge: (file, type) => fetch(`/api/knowledge/import?type=${type}`, {
    method: "POST",
    headers: { "Content-Type": "application/octet-stream", "X-File-Name": encodeURIComponent(file.name), "X-Operator": "当前用户" },
    body: file,
  }).then(parseResponse),
  versions: () => fetch("/api/versions").then(parseResponse),
};
