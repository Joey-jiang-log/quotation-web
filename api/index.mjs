import {
  initKnowledgeBase,
  getOverview,
  searchModels,
  searchModelsBatch,
  confirmUserMapping,
  confirmMappingsBatch,
  listReviews,
  reviewCandidate,
  exportPendingReviews,
  previewQuote,
  selectQuoteCandidate,
  confirmQuoteLine,
  supplementQuoteJob,
  attachQuoteImages,
  exportQuote,
  previewKnowledgeImport,
  applyKnowledgeImport,
  applyKnowledgeFile,
  listVersions,
  syncConfirmedMappings,
  exportKnowledge,
  exportConfirmedReviews,
  withPersistentState,
} from "../server/knowledge.mjs";

initKnowledgeBase();

function sendJson(res, status, payload) {
  res.statusCode = status;
  res.setHeader("Content-Type", "application/json; charset=utf-8");
  res.setHeader("Cache-Control", "no-store, no-cache, must-revalidate");
  res.end(JSON.stringify(payload));
}

function readBody(req, limit = 25 * 1024 * 1024) {
  if (Buffer.isBuffer(req.body)) return Promise.resolve(req.body);
  if (typeof req.body === "string") return Promise.resolve(Buffer.from(req.body));
  if (req.body && typeof req.body === "object") return Promise.resolve(Buffer.from(JSON.stringify(req.body)));
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on("data", (chunk) => {
      size += chunk.length;
      if (size > limit) {
        reject(new Error("文件不能超过 25MB"));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on("end", () => resolve(Buffer.concat(chunks)));
    req.on("error", reject);
  });
}

function fileName(req, fallback) {
  try { return decodeURIComponent(req.headers["x-file-name"] || fallback); } catch { return fallback; }
}

export default async function handler(req, res) {
  const url = new URL(req.url, "https://quotation.local");
  const routedPath = url.searchParams.get("path");
  const pathname = routedPath ? `/api/${routedPath.replace(/^\/+/, "")}` : url.pathname;
  const writesSharedData = req.method !== "GET" || pathname === "/api/models/search";
  try {
    if (req.method === "POST" && pathname === "/api/quotes/preview") {
      let pricings;
      try { pricings = JSON.parse(url.searchParams.get("pricings") || "null"); } catch { pricings = null; }
      const fallbackPricing = {
        packaging: url.searchParams.get("packaging") || "彩盒",
        tax: url.searchParams.get("tax") || "未税",
        tier: url.searchParams.get("tier") || "4S",
      };
      const buffer = await readBody(req);
      const result = await withPersistentState(
        () => previewQuote(buffer, fileName(req, "客户询价.xlsx"), Array.isArray(pricings) ? pricings : fallbackPricing),
        { write: true },
      );
      return sendJson(res, 200, result);
    }
    const quoteImagesMatch = pathname.match(/^\/api\/quotes\/([\w-]+)\/images$/);
    if (req.method === "POST" && quoteImagesMatch) {
      const payload = JSON.parse((await readBody(req)).toString("utf8") || "{}");
      const result = await withPersistentState(() => attachQuoteImages(quoteImagesMatch[1], payload.images), { write: true });
      return sendJson(res, 200, url.searchParams.get("ack") === "1" ? { ok: true } : result);
    }
    return await withPersistentState(async () => {
    if (req.method === "GET" && pathname === "/api/overview") return sendJson(res, 200, getOverview());
    if (req.method === "GET" && pathname === "/api/models/search") {
      const query = url.searchParams.get("q")?.trim();
      if (!query) return sendJson(res, 400, { error: "请输入型号" });
      return sendJson(res, 200, await searchModels(query));
    }
    if (req.method === "POST" && pathname === "/api/models/search/batch") {
      const payload = JSON.parse((await readBody(req)).toString("utf8") || "{}");
      return sendJson(res, 200, await searchModelsBatch(payload.queries, { includeWeb: payload.includeWeb !== false }));
    }
    if (req.method === "POST" && pathname === "/api/mappings/confirm") {
      const payload = JSON.parse((await readBody(req)).toString("utf8") || "{}");
      return sendJson(res, 200, confirmUserMapping(payload.input, payload.targetInternal, payload.context, payload.reviewer, { oeNos: payload.oeNos, ufNos: payload.ufNos }));
    }
    if (req.method === "POST" && pathname === "/api/mappings/confirm-batch") {
      const payload = JSON.parse((await readBody(req)).toString("utf8") || "{}");
      return sendJson(res, 200, confirmMappingsBatch(payload.items, payload.context, payload.reviewer));
    }
    if (req.method === "GET" && pathname === "/api/reviews") return sendJson(res, 200, listReviews());
    if (req.method === "GET" && pathname === "/api/reviews/export") {
      res.statusCode = 200;
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      res.setHeader("Content-Disposition", `attachment; filename*=UTF-8''${encodeURIComponent("二次校对确认记录.xlsx")}`);
      res.setHeader("Cache-Control", "no-store");
      return res.end(exportConfirmedReviews());
    }
    if (req.method === "GET" && pathname === "/api/reviews/pending/export") {
      res.statusCode = 200;
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      res.setHeader("Content-Disposition", `attachment; filename*=UTF-8''${encodeURIComponent("待校对队列.xlsx")}`);
      res.setHeader("Cache-Control", "no-store");
      return res.end(exportPendingReviews());
    }
    const reviewMatch = pathname.match(/^\/api\/reviews\/(\d+)$/);
    if (req.method === "POST" && reviewMatch) {
      const payload = JSON.parse((await readBody(req)).toString("utf8") || "{}");
      return sendJson(res, 200, reviewCandidate(Number(reviewMatch[1]), payload.action, payload.reviewer, payload.targetInternal, payload.selectedOeNos, payload.selectedUfNos));
    }
    const quoteSelectMatch = pathname.match(/^\/api\/quotes\/([\w-]+)\/select$/);
    if (req.method === "POST" && quoteSelectMatch) {
      const payload = JSON.parse((await readBody(req)).toString("utf8") || "{}");
      return sendJson(res, 200, selectQuoteCandidate(quoteSelectMatch[1], payload.lineIndex, payload.modelId));
    }
    const quoteConfirmMatch = pathname.match(/^\/api\/quotes\/([\w-]+)\/confirm$/);
    if (req.method === "POST" && quoteConfirmMatch) {
      const payload = JSON.parse((await readBody(req)).toString("utf8") || "{}");
      return sendJson(res, 200, confirmQuoteLine(quoteConfirmMatch[1], payload.lineIndex, payload.targetInternal, payload.reviewer));
    }
    const quoteSupplementMatch = pathname.match(/^\/api\/quotes\/([\w-]+)\/supplement$/);
    if (req.method === "POST" && quoteSupplementMatch) {
      const payload = JSON.parse((await readBody(req)).toString("utf8") || "{}");
      return sendJson(res, 200, supplementQuoteJob(quoteSupplementMatch[1], payload.items, payload.reviewer));
    }
    const quoteMatch = pathname.match(/^\/api\/quotes\/([\w-]+)\/export$/);
    if (req.method === "GET" && quoteMatch) {
      const buffer = await exportQuote(quoteMatch[1]);
      res.statusCode = 200;
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      res.setHeader("Content-Disposition", `attachment; filename*=UTF-8''${encodeURIComponent("外贸报价结果.xlsx")}`);
      return res.end(buffer);
    }
    if (req.method === "POST" && pathname === "/api/knowledge/preview") {
      const requestedType = url.searchParams.get("type");
      const type = ["models", "prices", "catalog", "relations"].includes(requestedType) ? requestedType : "models";
      return sendJson(res, 200, previewKnowledgeImport(await readBody(req), fileName(req, "知识库.xlsx"), type));
    }
    if (req.method === "POST" && pathname === "/api/knowledge/apply") {
      const payload = JSON.parse((await readBody(req)).toString("utf8") || "{}");
      return sendJson(res, 200, applyKnowledgeImport(payload.token, payload.operator));
    }
    if (req.method === "POST" && pathname === "/api/knowledge/import") {
      const requestedType = url.searchParams.get("type");
      const type = ["models", "prices", "catalog", "relations"].includes(requestedType) ? requestedType : "models";
      return sendJson(res, 200, applyKnowledgeFile(await readBody(req), fileName(req, "知识库.xlsx"), type, req.headers["x-operator"] || "当前用户"));
    }
    if (req.method === "GET" && pathname === "/api/versions") return sendJson(res, 200, listVersions());
    if (req.method === "POST" && pathname === "/api/knowledge/sync-confirmed") return sendJson(res, 200, syncConfirmedMappings());
    if (req.method === "GET" && pathname === "/api/knowledge/export") {
      const requestedType = url.searchParams.get("type");
      const type = ["models", "prices", "catalog"].includes(requestedType) ? requestedType : "models";
      const filename = type === "prices" ? "海福来-最新价格库.xlsx" : type === "catalog" ? "海福来-最新产品目录.xlsx" : "海福来-最新大厂型号匹配表.xlsx";
      res.statusCode = 200;
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      res.setHeader("Content-Disposition", `attachment; filename*=UTF-8''${encodeURIComponent(filename)}`);
      res.setHeader("Cache-Control", "no-store");
      return res.end(await exportKnowledge(type));
    }
    return sendJson(res, 404, { error: "接口不存在" });
    }, { write: writesSharedData });
  } catch (error) {
    console.error(error);
    if (!res.writableEnded) return sendJson(res, 500, { error: error?.message || "处理失败，请稍后重试" });
  }
}
