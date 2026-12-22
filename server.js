const express = require("express");
const XLSX = require("xlsx");
const path = require("path");

const app = express();
const PORT = process.env.PORT || 10000;
const SCHEDULE_URL = "https://chptk.ru/pages/raspisanie/2026-2027/raspisanie_1_semestr_2026-2027.xls";
const REPLACEMENTS_URL = "https://docs.google.com/document/d/1QmuY_zNP8caaCW5EYCOvmLAkbXGOGwkMf0OBI8kkS5s/pub?embedded=true";
const cache = { value: null, at: 0 };
const TTL = 10 * 60 * 1000;

app.use(express.static(path.join(__dirname, "public")));
app.get("/healthz", (_req, res) => res.json({ ok: true }));

function clean(v) { return String(v ?? "").replace(/\s+/g, " ").trim(); }
function extractGroupRows(workbook) {
  const result = [];
  for (const sheetName of workbook.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1, defval: "" });
    for (let r = 0; r < rows.length; r++) {
      const rowText = rows[r].map(clean).join(" ");
      if (/ЭС\s*[-–]?\s*15/i.test(rowText)) {
        const start = Math.max(0, r - 1);
        const end = Math.min(rows.length, r + 12);
        result.push({ sheet: sheetName, rows: rows.slice(start, end).map(row => row.map(clean).filter(Boolean)) });
      }
    }
  }
  return result;
}
async function loadData(force = false) {
  if (!force && cache.value && Date.now() - cache.at < TTL) return cache.value;
  const [scheduleResponse, replacementsResponse] = await Promise.all([
    fetch(SCHEDULE_URL, { headers: { "User-Agent": "ES15-Schedule/1.0" } }),
    fetch(REPLACEMENTS_URL, { headers: { "User-Agent": "ES15-Schedule/1.0" } })
  ]);
  if (!scheduleResponse.ok) throw new Error("Не удалось получить официальный файл расписания: HTTP " + scheduleResponse.status);
  if (!replacementsResponse.ok) throw new Error("Не удалось получить документ замен: HTTP " + replacementsResponse.status);
  const bytes = Buffer.from(await scheduleResponse.arrayBuffer());
  const workbook = XLSX.read(bytes, { type: "buffer" });
  const groupSchedule = extractGroupRows(workbook);
  const html = await replacementsResponse.text();
  const text = html
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<br\s*\/?\s*>/gi, "\n")
    .replace(/<\/(p|div|tr|li|h[1-6])>/gi, "\n")
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/g, " ").replace(/&amp;/g, "&")
    .replace(/&#39;/g, "'").replace(/&quot;/g, '"')
    .replace(/\s+/g, " ").trim();
  const replacementMatches = text.split(/(?=ЭС\s*[-–]?\s*15)/i).filter(part => /^ЭС\s*[-–]?\s*15/i.test(part));
  const data = {
    updatedAt: new Date().toISOString(),
    scheduleSource: SCHEDULE_URL,
    replacementsSource: REPLACEMENTS_URL,
    groupSchedule,
    replacements: replacementMatches,
    scheduleFound: groupSchedule.length > 0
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
    res.status(502).json({ error: error.message, scheduleSource: SCHEDULE_URL, replacementsSource: REPLACEMENTS_URL });
  }
});
app.listen(PORT, () => console.log("ЭС-15 Schedule запущен на порту " + PORT));
