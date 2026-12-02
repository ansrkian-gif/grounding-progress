// Daily GI grounding score. One site ID counts once.
// Window: 1 Dec 2026 00:00:00 through the run time (Kuwait).
import { execFileSync } from "child_process";
import fs from "fs";
import os from "os";
import path from "path";
import { fileURLToPath } from "url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const xlsx = path.join(__dirname, "Grounding installation progress.xlsx");
const dashDir = path.join(__dirname, "dashboard");
const canvasPath =
  "C:\\Users\\HP\\.cursor\\projects\\c-Users-HP-OneDrive-Desktop-Project-Progress\\canvases\\grounding-progress.canvas.tsx";
const TARGET = 250;
const WINDOW_START = "2026-12-01 00:00:00";
const PLAN_END = "2026-12-31";
const WD = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

function kuwaitStamp(date = new Date()) {
  const parts = new Intl.DateTimeFormat("en-GB", {
    timeZone: "Asia/Kuwait",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
    second: "2-digit",
    hourCycle: "h23",
  }).formatToParts(date);
  const get = (type) => parts.find((p) => p.type === type).value;
  return `${get("year")}-${get("month")}-${get("day")} ${get("hour")}:${get("minute")}:${get("second")}`;
}

function parseDay(iso) {
  const [y, m, d] = iso.split("-").map(Number);
  return new Date(Date.UTC(y, m - 1, d));
}
function fmtDay(d) {
  const y = d.getUTCFullYear();
  const m = String(d.getUTCMonth() + 1).padStart(2, "0");
  const day = String(d.getUTCDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
}
function addDays(iso, n) {
  const d = parseDay(iso);
  d.setUTCDate(d.getUTCDate() + n);
  return fmtDay(d);
}
function weekday(iso) {
  return parseDay(iso).getUTCDay();
}
function shortDay(iso) {
  const d = parseDay(iso);
  return `${d.getUTCDate()} ${MONTHS[d.getUTCMonth()]}`;
}
function longDay(iso) {
  const d = parseDay(iso);
  return `${d.getUTCDate()} ${MONTHS[d.getUTCMonth()]} ${d.getUTCFullYear()}`;
}
function weekStart(iso) {
  return addDays(iso, -weekday(iso));
}

function decode(xml) {
  return xml
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(Number(n)))
    .replace(/&amp;/g, "&");
}

function readSheet(file) {
  const outDir = fs.mkdtempSync(path.join(os.tmpdir(), "grounding-"));
  const ps = `
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::ExtractToDirectory('${file.replace(/'/g, "''")}', '${outDir.replace(/'/g, "''")}')
`;
  execFileSync("powershell", ["-NoProfile", "-Command", ps], { stdio: "ignore" });
  const ssXml = fs.readFileSync(path.join(outDir, "xl/sharedStrings.xml"), "utf8");
  const sheet = fs.readFileSync(path.join(outDir, "xl/worksheets/sheet1.xml"), "utf8");
  fs.rmSync(outDir, { recursive: true, force: true });
  const strings = [];
  for (const si of ssXml.matchAll(/<si\b[^>]*>([\s\S]*?)<\/si>/g)) {
    const texts = [...si[1].matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map((m) => decode(m[1]));
    strings.push(texts.join(""));
  }
  const rows = [];
  for (const row of sheet.matchAll(/<row\b[^>]*>([\s\S]*?)<\/row>/g)) {
    const cells = {};
    for (const c of row[1].matchAll(/<c\b([^>]*)>([\s\S]*?)<\/c>|<c\b([^>]*)\/>/g)) {
      const attrs = c[1] || c[3] || "";
      const body = c[2] || "";
      const ref = (attrs.match(/r="([A-Z]+)\d+"/) || [])[1];
      if (!ref) continue;
      const type = (attrs.match(/t="([^"]+)"/) || [])[1] || "";
      let value = "";
      if (type === "s") {
        const v = (body.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
        value = strings[Number(v)] ?? "";
      } else if (type === "inlineStr") {
        value = decode((body.match(/<t\b[^>]*>([\s\S]*?)<\/t>/) || [])[1] || "");
      } else {
        value = (body.match(/<v>([\s\S]*?)<\/v>/) || [])[1] || "";
      }
      cells[ref] = value;
    }
    rows.push(cells);
  }
  const header = rows[0];
  const colOf = (name) => Object.keys(header).find((k) => header[k] === name);
  const want = ["Task Id", "Title", "Task Status", "Site ID", "Complete Time", "Assign To FME Full Name"];
  const map = Object.fromEntries(want.map((name) => [name, colOf(name)]));
  return rows
    .slice(1)
    .map((r) => {
      const o = {};
      for (const name of want) o[name] = (r[map[name]] || "").trim();
      return o;
    })
    .filter((r) => r["Task Id"]);
}

function round2(n) {
  return Math.round(n * 100) / 100;
}

const reportAt = kuwaitStamp();
const reportDay = reportAt.slice(0, 10);
const fileMtime = kuwaitStamp(fs.statSync(xlsx).mtime);
const allRows = readSheet(xlsx);
const doneRows = allRows.filter((r) => /^(closed|completed)$/i.test(r["Task Status"]) && r["Complete Time"] && r["Site ID"]);

const bySite = new Map();
for (const row of doneRows) {
  const list = bySite.get(row["Site ID"]) || [];
  list.push(row);
  bySite.set(row["Site ID"], list);
}
for (const list of bySite.values()) {
  list.sort((a, b) => a["Complete Time"].localeCompare(b["Complete Time"]) || a["Task Id"].localeCompare(b["Task Id"]));
}

const repeats = [...bySite.entries()]
  .filter(([, list]) => list.length > 1)
  .map(([site, list]) => ({
    site,
    entries: list.map((r) => ({
      taskId: r["Task Id"],
      complete: r["Complete Time"],
      status: r["Task Status"],
    })),
  }))
  .sort((a, b) => a.site.localeCompare(b.site, undefined, { numeric: true }));

const counted = [];
for (const [site, list] of bySite) {
  const inWindow = list.filter((r) => r["Complete Time"] >= WINDOW_START && r["Complete Time"] <= reportAt);
  if (!inWindow.length) continue;
  const kept = inWindow[0];
  counted.push({
    site,
    day: kept["Complete Time"].slice(0, 10),
    complete: kept["Complete Time"],
    taskId: kept["Task Id"],
    status: kept["Task Status"],
    extra: inWindow.length - 1,
    fme: kept["Assign To FME Full Name"],
  });
}
counted.sort((a, b) => a.complete.localeCompare(b.complete) || a.site.localeCompare(b.site, undefined, { numeric: true }));

const closed = counted.length;
const pending = Math.max(0, TARGET - closed);
const days = [];
for (let d = WINDOW_START.slice(0, 10); d <= reportDay; d = addDays(d, 1)) days.push(d);

const byDate = Object.fromEntries(days.map((d) => [d, 0]));
for (const row of counted) byDate[row.day] = (byDate[row.day] || 0) + 1;

let running = 0;
const daily = days.map((d) => {
  const n = byDate[d] || 0;
  running += n;
  return {
    day: d,
    label: shortDay(d),
    long: longDay(d),
    weekday: WD[weekday(d)],
    friday: weekday(d) === 5,
    closed: n,
    cumulative: running,
    open: TARGET - running,
  };
});

const weekMap = new Map();
for (const row of daily) {
  const start = weekStart(row.day);
  const cur = weekMap.get(start) || { start, end: addDays(start, 6), closed: 0, friday: 0 };
  cur.closed += row.closed;
  if (row.friday) cur.friday += row.closed;
  weekMap.set(start, cur);
}
let weekRun = 0;
const windowDay = WINDOW_START.slice(0, 10);
const weeks = [...weekMap.values()].map((w) => {
  weekRun += w.closed;
  const shownStart = w.start < windowDay ? windowDay : w.start;
  const endLabel = w.end > reportDay ? reportDay : w.end;
  return {
    label: `${shortDay(shownStart)}–${shortDay(endLabel)}`,
    closed: w.closed,
    friday: w.friday,
    cumulative: weekRun,
    partial: w.end > reportDay,
  };
});

const plan = [];
for (let d = addDays(reportDay, 1); d <= PLAN_END; d = addDays(d, 1)) {
  if (weekday(d) !== 5) plan.push(d);
}
const planDays = plan.length;
const rate = planDays ? round2(pending / planDays) : 0;
const low = planDays ? Math.floor(pending / planDays) : 0;
const highDays = planDays ? pending - low * planDays : 0;
const lowDays = planDays - highDays;
const pace = low + 1;
const paceDaysNeeded = pace > 0 ? Math.ceil(pending / pace) : 0;
let finish = "";
if (paceDaysNeeded > 0 && paceDaysNeeded <= plan.length) finish = plan[paceDaysNeeded - 1];
const fridayLeft = [];
for (let d = addDays(reportDay, 1); d <= PLAN_END; d = addDays(d, 1)) {
  if (weekday(d) === 5) fridayLeft.push(d);
}
const saturdays = plan.filter((d) => weekday(d) === 6);

const data = {
  generatedAt: reportAt,
  fileSavedAt: fileMtime,
  windowStart: WINDOW_START,
  windowEnd: reportAt,
  target: TARGET,
  sourceRows: allRows.length,
  closedRowsInWindow: doneRows.filter((r) => r["Complete Time"] >= WINDOW_START && r["Complete Time"] <= reportAt).length,
  uniqueSites: closed,
  pending,
  repeats,
  daily,
  weeks,
  planDays,
  rate,
  low,
  highDays,
  lowDays,
  pace,
  finish,
  fridayLeft,
  saturdays,
  fridayClosed: daily.filter((d) => d.friday).reduce((s, d) => s + d.closed, 0),
  otherClosed: closed - daily.filter((d) => d.friday).reduce((s, d) => s + d.closed, 0),
};
fs.mkdirSync(dashDir, { recursive: true });
fs.writeFileSync(path.join(dashDir, "data.json"), JSON.stringify(data, null, 2));
fs.mkdirSync(path.dirname(canvasPath), { recursive: true });
fs.writeFileSync(canvasPath, canvas(data));
console.log(JSON.stringify({
  uniqueSites: data.uniqueSites,
  pending: data.pending,
  rate: data.rate,
  planDays: data.planDays,
  repeats: data.repeats.map((r) => ({ site: r.site, n: r.entries.length, times: r.entries.map((e) => e.complete) })),
  daily: data.daily.map((d) => [d.day, d.closed]),
  reportAt: data.generatedAt,
}, null, 2));

function esc(s) {
  return String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function html(d) {
  const pct = d.target ? Math.round((d.uniqueSites / d.target) * 1000) / 10 : 0;
  const dailyRows = d.daily
    .map(
      (row) => `<tr class="${row.friday ? "fri" : ""}"><td>${esc(row.long)}</td><td>${esc(row.weekday)}</td><td class="num">${row.closed}</td><td class="num">${row.cumulative}</td><td class="num">${row.open}</td></tr>`
    )
    .join("");
  const weekRows = d.weeks
    .map(
      (w) => `<tr><td>${esc(w.label)}${w.partial ? " (through the run)" : ""}</td><td class="num">${w.closed}</td><td class="num">${w.friday}</td><td class="num">${w.cumulative}</td></tr>`
    )
    .join("");
  const repeatRows = d.repeats
    .map((r) => {
      const lines = r.entries.map((e) => `${esc(e.complete)} · ${esc(e.taskId)} · ${esc(e.status)}`).join("<br>");
      const inScore = r.entries.some((e) => e.complete >= d.windowStart && e.complete <= d.windowEnd);
      return `<tr><td>${esc(r.site)}</td><td class="num">${r.entries.length}</td><td>${lines}</td><td>${inScore ? "1 in this report" : "before 1 Dec, not in this report"}</td></tr>`;
    })
    .join("");
  const rateText = d.planDays
    ? `${d.pending} ÷ ${d.planDays} = ${d.rate} sites per plan day`
    : "No plan days left in December.";
  const splitText =
    d.planDays && d.highDays
      ? `${d.lowDays} plan days at ${d.low} and ${d.highDays} plan days at ${d.pace} also land on ${d.pending}.`
      : d.planDays
        ? `That is exact: ${d.planDays} plan days at ${d.low}.`
        : "";
  const finishText =
    d.finish
      ? `A flat ${d.pace} per plan day finishes on ${longDay(d.finish)}.`
      : "";
  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>GI grounding progress</title>
<style>
  body { margin: 0; font-family: "Segoe UI", sans-serif; color: #1c1c1c; background: #f6f6f4; }
  main { max-width: 880px; margin: 0 auto; padding: 28px 20px 48px; }
  h1 { font-size: 28px; margin: 0 0 8px; }
  h2 { font-size: 18px; margin: 28px 0 8px; }
  p { line-height: 1.45; }
  .muted { color: #555; font-size: 14px; }
  .bar { height: 18px; background: #e4e4e0; border-radius: 4px; overflow: hidden; }
  .bar > span { display: block; height: 100%; background: #1f7a4d; }
  .stats { display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin: 16px 0; }
  .stat { background: #fff; border: 1px solid #ddd; padding: 12px; }
  .stat b { display: block; font-size: 26px; }
  .stat span { color: #555; font-size: 13px; }
  table { width: 100%; border-collapse: collapse; background: #fff; }
  th, td { border-bottom: 1px solid #e4e4e0; text-align: left; padding: 7px 8px; font-size: 14px; vertical-align: top; }
  th { background: #efefeb; }
  td.num, th.num { text-align: right; }
  tr.fri td { background: #f7f1df; }
  .note { background: #fff; border: 1px solid #ddd; padding: 12px 14px; }
  @media (max-width: 700px) { .stats { grid-template-columns: 1fr 1fr; } }
</style>
</head>
<body>
<main>
  <h1>GI grounding progress</h1>
  <p class="muted">One site ID counts as one, even when the export has several tasks for that site. Window: 1 Dec 2026 00:00 through ${esc(d.generatedAt)} Kuwait. Workbook saved ${esc(d.fileSavedAt)}. Source rows in the file: ${d.sourceRows}. Task rows in the window: ${d.closedRowsInWindow}. Sites counted: ${d.uniqueSites}.</p>
  <div class="bar" title="${d.uniqueSites} of ${d.target}"><span style="width:${pct}%"></span></div>
  <p class="muted">${d.uniqueSites} of ${d.target} sites (${pct}%). ${d.pending} still open.</p>
  <section class="stats">
    <div class="stat"><b>${d.uniqueSites}</b><span>Sites closed</span></div>
    <div class="stat"><b>${d.pending}</b><span>Still open of 250</span></div>
    <div class="stat"><b>${d.rate}</b><span>Required per plan day</span></div>
    <div class="stat"><b>${d.planDays}</b><span>Plan days after this run</span></div>
  </section>
  <div class="note">
    <p><b>${esc(rateText)}.</b> ${esc(splitText)} ${esc(finishText)}</p>
    <p>Friday closures stay in the site count and in the day and week scores. Fridays are left out of the plan: ${d.fridayLeft.map((day) => longDay(day)).join(", ")}. Saturdays stay in the plan: ${d.saturdays.map((day) => longDay(day)).join(", ")}. This run's own date is already in the score, so the plan starts the next day.</p>
  </div>
  <h2>Closed by date</h2>
  <p class="muted">Unique sites, placed on the earliest completion time inside the window. Friday rows are shaded. Days with zero closures are listed so the run covers every date from 1 Dec through today.</p>
  <table>
    <thead><tr><th>Date</th><th>Weekday</th><th class="num">Sites</th><th class="num">Running total</th><th class="num">Still open of 250</th></tr></thead>
    <tbody>${dailyRows}</tbody>
  </table>
  <h2>Closed by week</h2>
  <p class="muted">Weeks run Sunday through Saturday. Friday sites sit inside the week total.</p>
  <table>
    <thead><tr><th>Week</th><th class="num">Sites</th><th class="num">Of which Friday</th><th class="num">Running total</th></tr></thead>
    <tbody>${weekRows}</tbody>
  </table>
  <h2>Repeated site IDs</h2>
  <p class="muted">These site IDs appear more than once in the workbook. Each one counts as a single site.</p>
  ${
    d.repeats.length
      ? `<table><thead><tr><th>Site ID</th><th class="num">Rows</th><th>Completions</th><th>How it is counted</th></tr></thead><tbody>${repeatRows}</tbody></table>`
      : `<p>No site ID is repeated in this workbook.</p>`
  }
  <h2>Daily run</h2>
  <p class="muted">This page is rebuilt every day at 7:00 PM Kuwait time from Grounding installation progress.xlsx. The extract in the screen recording is Query Task (Ooredoo), task type PLM, status closed and completed, title _GI grounding cable, completion time from 1 Dec 2026 00:00 through the run time, then Export, saved over the same workbook.</p>
</main>
</body>
</html>`;
}

function js(value) {
  return JSON.stringify(value);
}

function canvas(d) {
  const pct = d.target ? Math.round((d.uniqueSites / d.target) * 1000) / 10 : 0;
  const labels = d.daily.map((row) => row.label);
  const other = d.daily.map((row) => (row.friday ? 0 : row.closed));
  const friday = d.daily.map((row) => (row.friday ? row.closed : 0));
  const usageSegments = [{ id: "other", value: d.otherClosed, color: "green" }];
  if (d.fridayClosed > 0) usageSegments.push({ id: "friday", value: d.fridayClosed, color: "yellow" });
  const barSeries = [{ name: "Sites closed, other days", data: other, tone: "success" }];
  if (d.fridayClosed > 0) barSeries.push({ name: "Sites closed on Friday", data: friday, tone: "warning" });
  const cumulative = d.daily.map((row) => row.cumulative);
  const tones = d.daily.map((row) => (row.friday ? '"info"' : "undefined")).join(", ");
  const dateRows = d.daily
    .map((row) => `            [${js(row.long)}, ${js(row.weekday)}, ${js(String(row.closed))}, ${js(String(row.cumulative))}, ${js(String(row.open))}]`)
    .join(",\n");
  const weekLabels = d.weeks.map((w) => w.label);
  const weekOther = d.weeks.map((w) => w.closed - w.friday);
  const weekFriday = d.weeks.map((w) => w.friday);
  const weekSeries = [{ name: "Sites closed, other days", data: weekOther, tone: "success" }];
  if (d.fridayClosed > 0) weekSeries.push({ name: "Sites closed on Friday", data: weekFriday, tone: "warning" });
  const scoreNote = d.fridayClosed > 0
    ? `Green is unique sites closed Sunday–Thursday and Saturday (${d.otherClosed}). Yellow is unique sites closed on Friday (${d.fridayClosed}). Both are inside the ${d.uniqueSites}.`
    : `All ${d.uniqueSites} unique sites in this window were closed on days other than Friday. A Friday closure is included in the score when it happens.`;
  const weekRows = d.weeks
    .map((w) => `            [${js(w.label + (w.partial ? " (through the run)" : ""))}, ${js(String(w.closed))}, ${js(String(w.friday))}, ${js(String(w.cumulative))}]`)
    .join(",\n");
  const repeatRows = d.repeats
    .map((r) => {
      const inScore = r.entries.some((e) => e.complete >= d.windowStart && e.complete <= d.windowEnd);
      const detail = r.entries.map((e) => `${e.complete} ${e.taskId}`).join("; ");
      return `            [${js(r.site)}, ${js(String(r.entries.length))}, ${js(detail)}, ${js(inScore ? "1 in this report" : "before 1 Dec, not in this report")}]`;
    })
    .join(",\n");
  const rateLine = d.planDays
    ? `${d.pending} still open ÷ ${d.planDays} plan days = ${d.rate} sites per plan day.`
    : "No plan days remain in December.";
  const splitLine =
    d.planDays && d.highDays
      ? ` ${d.lowDays} plan days at ${d.low} and ${d.highDays} plan days at ${d.pace} also land on ${d.pending}.`
      : "";
  const finishLine = d.finish ? ` A flat ${d.pace} per plan day finishes on ${longDay(d.finish)}.` : "";
  const fridayList = d.fridayLeft.map((day) => longDay(day)).join(", ");
  const saturdayList = d.saturdays.map((day) => longDay(day)).join(", ");
  const repeatBlock = d.repeats.length
    ? `
      <Stack gap={8}>
        <H2>Repeated site IDs</H2>
        <Text size="small" tone="tertiary">
          Each of these site IDs has more than one task row. The score counts the site once.
        </Text>
        <Table
          headers={["Site ID", "Rows", "Completions", "Counted as"]}
          columnAlign={["left", "right", "left", "left"]}
          rows={[
${repeatRows}
          ]}
        />
      </Stack>`
    : "";
  return `import {
  BarChart,
  Callout,
  Divider,
  Grid,
  H1,
  H2,
  LineChart,
  Stack,
  Stat,
  Table,
  Text,
  UsageBar,
} from "cursor/canvas";

export default function GroundingProgress() {
  return (
    <Stack gap={24}>
      <Stack gap={6}>
        <H1>GI grounding, one count per site</H1>
        <Text tone="secondary">
          ${d.uniqueSites} unique sites closed out of ${d.target}, from 1 Dec 2026 00:00 through ${d.generatedAt} Kuwait.
          Workbook saved ${d.fileSavedAt}. ${d.closedRowsInWindow} task rows in that window collapse to ${d.uniqueSites} sites.
          A repeated site ID counts once, on its earliest completion inside the window.
        </Text>
      </Stack>

      <UsageBar
        total={${d.target}}
        topLeftLabel="${d.uniqueSites} of ${d.target} sites (${pct}%)"
        topRightLabel="${d.pending} still open"
        segments={${js(usageSegments)}}
      />
      <Text size="small" tone="tertiary">
        ${scoreNote} The open stretch is the ${d.pending} sites still to close.
      </Text>

      <Grid columns={4} gap={16}>
        <Stat value="${d.uniqueSites}" label="Unique sites closed" tone="success" />
        <Stat value="${d.pending}" label="Still open of 250" />
        <Stat value="${d.rate}" label="Required per plan day" tone="warning" />
        <Stat value="${d.planDays}" label="Plan days after this run" />
      </Grid>

      <Callout tone="info" title="Friday closures stay in the score. Fridays stay out of the pace.">
        ${rateLine}${splitLine}${finishLine} Fridays left out of the plan: ${fridayList}. Saturdays kept in the plan: ${saturdayList}.
      </Callout>

      <Stack gap={8}>
        <H2>Sites closed by date</H2>
        <Text size="small" tone="tertiary">
          Unique sites per calendar day, from 1 Dec through the run. The dashed line is the ${d.rate} pace now required on each remaining plan day.
        </Text>
        <BarChart
          categories={${js(labels)}}
          stacked
          height={220}
          series={${js(barSeries)}}
          referenceLines={[{ value: ${d.rate}, label: "${d.rate} pace", tone: "warning" }]}
        />
        <Text size="small" tone="tertiary">
          Horizontal axis: completion date. Vertical axis: unique sites closed that day.
        </Text>
        <Table
          headers={["Date", "Weekday", "Sites", "Running total", "Still open of 250"]}
          columnAlign={["left", "left", "right", "right", "right"]}
          striped
          stickyHeader
          rowTone={[${tones}]}
          rows={[
${dateRows}
          ]}
        />
      </Stack>

      <Stack gap={8}>
        <H2>Running total</H2>
        <LineChart
          categories={${js(labels)}}
          height={200}
          series={[{ name: "Cumulative unique sites", data: ${js(cumulative)}, tone: "success" }]}
          fill
        />
        <Text size="small" tone="tertiary">
          Horizontal axis: date. Vertical axis: cumulative unique sites closed since 1 Dec.
        </Text>
      </Stack>

      <Stack gap={8}>
        <H2>Sites closed by week</H2>
        <Text size="small" tone="tertiary">
          Weeks run Sunday through Saturday. Friday sites sit inside the week total.
        </Text>
        <BarChart
          categories={${js(weekLabels)}}
          stacked
          height={200}
          showValues
          series={${js(weekSeries)}}
        />
        <Text size="small" tone="tertiary">
          Horizontal axis: week. Vertical axis: unique sites closed.
        </Text>
        <Table
          headers={["Week (Sun–Sat)", "Sites", "Of which Friday", "Running total"]}
          columnAlign={["left", "right", "right", "right"]}
          rows={[
${weekRows}
          ]}
        />
      </Stack>
${repeatBlock}

      <Divider />

      <Stack gap={8}>
        <H2>Pace to clear the remaining ${d.pending} by 31 Dec</H2>
        <Text>
          ${rateLine}${splitLine}${finishLine}
        </Text>
        <Table
          headers={["Rule", "What it does to the rate"]}
          rows={[
            ["Window already scored", "1 Dec 2026 00:00 through ${d.generatedAt}"],
            ["Plan window", "${longDay(addDays(reportDay, 1))} through 31 Dec 2026"],
            ["Fridays left out", ${js(fridayList)}],
            ["Plan days", ${js(String(d.planDays))}],
            ["Saturdays kept in", ${js(saturdayList)}],
            ["Required average", ${js(`${d.pending} ÷ ${d.planDays} = ${d.rate} sites`)}],
          ]}
        />
        <Text size="small" tone="tertiary">
          Rebuilt from Grounding installation progress.xlsx. The 7:00 PM job uses this same file, scores 1 Dec through that run, and counts each site ID once.
        </Text>
      </Stack>
    </Stack>
  );
}
`;
}
