const express = require("express");
const XLSX = require("xlsx");
const axios = require("axios");
const path = require("path");

const app = express();
const PORT = process.env.PORT || 10000;
const OFFICIAL_PAGE = "https://chptk.ru/raspis/index.html";
const REPLACEMENTS_URL = "https://docs.google.com/document/d/1QmuY_zNP8caaCW5EYCOvmLAkbXGOGwkMf0OBI8kkS5s/pub?embedded=true";
const cache = { value: null, at: 0 };
const TTL = 10 * 60 * 1000;

app.use(express.static(path.join(__dirname, "public")));
app.get("/healthz", (_req, res) => res.json({ ok: true }));

function clean(v) { return String(v ?? "").replace(/\s+/g, " ").trim(); }
function isES15(value) { return /ЭС\s*[-–—]?\s*15(?:\b|к)/i.test(clean(value)); }

const http = axios.create({
  timeout: 60000,
  maxRedirects: 5,
  headers: {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131.0 Safari/537.36",
    "Accept": "text/html,application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,*/*"
  }
});

async function requestWithRetry(url, options = {}, attempts = 2) {\n  let lastError;\n  for (let attempt = 1; attempt <= attempts; attempt++) {\n    try { return await http.get(url, options); }\n    catch (error) { lastError = error; if (attempt < attempts) await new Promise(resolve => setTimeout(resolve, 1200)); }\n  }\n  throw lastError;\n}\n\nasync function discoverScheduleUrl() {
  const page = await requestWithRetry(OFFICIAL_PAGE, { responseType: "text" });
  const html = page.data;
  const links = [...html.matchAll(/<a\b[^>]*href=["']([^"']+)["'][^>]*>([\s\S]*?)<\/a>/gi)];
  const match = links.find(([, href, label]) => /расписание занятий на 1 семестр/i.test(label.replace(/<[^>]+>/g, " ")) || /raspisanie_1_semestr_2026-2027\.(xlsx?|xlsm)/i.test(href));
  if (!match) throw new Error("Не удалось найти Excel-файл на официальной странице ЧПТК");
  return new URL(match[1], OFFICIAL_PAGE).href;
}

function extractGroupRows(workbook) {
  const result = [];
  for (const sheetName of workbook.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1, defval: "" });
    if (isES15(sheetName)) {
      result.push({ sheet: sheetName, rows: rows.map(row => row.map(clean).filter(Boolean)).filter(row => row.length) });
      continue;
    }
    for (let r = 0; r < rows.length; r++) {
      if (rows[r].some(cell => isES15(cell))) {
        const start = Math.max(0, r - 1);
        const end = Math.min(rows.length, r + 14);
        result.push({ sheet: sheetName, rows: rows.slice(start, end).map(row => row.map(clean).filter(Boolean)).filter(row => row.length) });
      }
    }
  }
  return result;
}

async function loadData(force = false) {
  if (!force && cache.value && Date.now() - cache.at < TTL) return cache.value;
  const scheduleUrl = await discoverScheduleUrl();
  const [scheduleResponse, replacementsResponse] = await Promise.all([
    http.get(scheduleUrl, { responseType: "arraybuffer" }),
    http.get(REPLACEMENTS_URL, { responseType: "text" })
  ]);
  const bytes = Buffer.from(scheduleResponse.data);
  const workbook = XLSX.read(bytes, { type: "buffer" });
  const groupSchedule = extractGroupRows(workbook);
  const html = replacementsResponse.data;
  const text = html
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<br\s*\/?\s*>/gi, "\n")
    .replace(/<\/(p|div|tr|li|h[1-6])>/gi, "\n")
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/g, " ").replace(/&amp;/g, "&")
    .replace(/&#39;/g, "'").replace(/&quot;/g, '"')
    .replace(/\s+/g, " ").trim();
  const replacementMatches = text.split(/(?=ЭС\s*[-–—]?\s*15)/i).filter(part => /^ЭС\s*[-–—]?\s*15/i.test(part));
  const data = {
    updatedAt: new Date().toISOString(),
    scheduleSource: scheduleUrl,
    officialPage: OFFICIAL_PAGE,
    replacementsSource: REPLACEMENTS_URL,
    groupSchedule,
    replacements: replacementMatches,
    scheduleFound: groupSchedule.length > 0,
    workbookSheets: workbook.SheetNames
  };
  cache.value = data;
  cache.at = Date.now();
  return data;
}

app.get("/api/data", async (req, res) => {
  try {
    res.set("Cache-Control", "no-store");
    res.json(await loadData(req.query.refresh === "1"));
  } catch (error) {
    console.error("Ошибка загрузки официального расписания:", error);
    res.status(502).json({ error: error.message, officialPage: OFFICIAL_PAGE, replacementsSource: REPLACEMENTS_URL });
  }
});
app.listen(PORT, () => console.log("ЭС-15 Schedule запущен на порту " + PORT));
