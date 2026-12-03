// Rebuild the grounding dashboard from the same workbook.
// Window: 1 Nov 2026 00:00 through the run time. Each site ID counts once.
import { execFileSync } from "child_process";
import fs from "fs";
import os from "os";
import path from "path";
import { fileURLToPath } from "url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(__dirname, "..");
const xlsx = path.join(root, "Grounding installation progress.xlsx");
const canvasPath =
  process.env.GROUNDING_CANVAS ||
  path.join(
    process.env.USERPROFILE || "",
    ".cursor",
    "projects",
    "c-Users-HP-OneDrive-Desktop-Project-Progress",
    "canvases",
    "grounding-progress.canvas.tsx",
  );
const reportPath = path.join(root, "last-report.json");
const logPath = path.join(root, "daily-report.log");

const TARGET = 250;
const WINDOW_START = new Date(2026, 10, 1, 0, 0, 0);
const PLAN_END = new Date(2026, 11, 31);
const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const WEEKDAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

function log(line) {
  const text = `${new Date().toISOString()} ${line}\n`;
  fs.appendFileSync(logPath, text);
  console.log(line);
}

function decodeXml(value) {
  return value
    .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(Number(n)))
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

function columnIndex(letters) {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

function parseStamp(value) {
  const match = /^(\d{4})-(\d{2})-(\d{2})(?: (\d{2}):(\d{2}):(\d{2}))?$/.exec(value.trim());
  if (!match) return null;
  return new Date(
    Number(match[1]),
    Number(match[2]) - 1,
    Number(match[3]),
    Number(match[4] || 0),
    Number(match[5] || 0),
    Number(match[6] || 0),
  );
}

function dayKey(date) {
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, "0");
  const d = String(date.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

function shortDay(date) {
  return `${date.getDate()} ${MONTHS[date.getMonth()]}`;
}

function fullDay(date) {
  return `${date.getDate()} ${MONTHS[date.getMonth()]} ${date.getFullYear()}`;
}

function clock(date) {
  const h = String(date.getHours()).padStart(2, "0");
  const m = String(date.getMinutes()).padStart(2, "0");
  return `${h}:${m}`;
}

function weekStart(date) {
  const start = new Date(date.getFullYear(), date.getMonth(), date.getDate());
  start.setDate(start.getDate() - start.getDay());
  return start;
}

function addDays(date, days) {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate() + days, date.getHours(), date.getMinutes(), date.getSeconds());
}

function formatRate(value) {
  if (!Number.isFinite(value)) return "0";
  const rounded = Math.round(value * 100) / 100;
  return String(rounded);
}

function readWorkbook(file) {
  const outDir = fs.mkdtempSync(path.join(os.tmpdir(), "grounding-"));
  try {
    try {
      execFileSync("tar", ["-xf", file, "-C", outDir], { stdio: "pipe" });
    } catch {
      execFileSync("unzip", ["-o", file, "-d", outDir], { stdio: "pipe" });
    }
    const ssXml = fs.readFileSync(path.join(outDir, "xl", "sharedStrings.xml"), "utf8");
    const sheet = fs.readFileSync(path.join(outDir, "xl", "worksheets", "sheet1.xml"), "utf8");
    const strings = [];
    for (const si of ssXml.matchAll(/<si\b[^>]*>([\s\S]*?)<\/si>/g)) {
      const texts = [...si[1].matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map((m) => decodeXml(m[1]));
      strings.push(texts.join(""));
    }
    const rows = [];
    for (const row of sheet.matchAll(/<row\b[^>]*>([\s\S]*?)<\/row>/g)) {
      const cells = [];
      for (const c of row[1].matchAll(/<c\b([^>]*)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const attrs = c[1] || "";
        const body = c[2] || "";
        const ref = (attrs.match(/r="([A-Z]+)\d+"/) || [])[1];
        if (!ref) continue;
        const type = (attrs.match(/t="([^"]+)"/) || [])[1] || "";
        let value = "";
        if (type === "s") {
          const v = (body.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
          value = strings[Number(v)] ?? "";
        } else if (type === "inlineStr") {
          value = decodeXml((body.match(/<t\b[^>]*>([\s\S]*?)<\/t>/) || [])[1] || "");
        } else {
          value = decodeXml((body.match(/<v>([\s\S]*?)<\/v>/) || [])[1] || "");
        }
        cells[columnIndex(ref)] = value;
      }
      rows.push(cells);
    }
    return rows;
  } finally {
    fs.rmSync(outDir, { recursive: true, force: true });
  }
}

function analyze(asOf) {
  const table = readWorkbook(xlsx);
  const header = table[0] || [];
  const col = (name) => header.findIndex((cell) => cell === name);
  const idx = {
    task: col("Task Id"),
    title: col("Title"),
    status: col("Task Status"),
    site: col("Site ID"),
    complete: col("Complete Time"),
  };
  for (const [name, index] of Object.entries(idx)) {
    if (index < 0) throw new Error(`Workbook is missing the ${name} column`);
  }

  const raw = [];
  for (const row of table.slice(1)) {
    const taskId = (row[idx.task] || "").trim();
    const siteId = (row[idx.site] || "").trim();
    if (!taskId && !siteId) continue;
    const status = (row[idx.status] || "").trim().toLowerCase();
    if (status !== "closed" && status !== "completed") continue;
    const complete = parseStamp(row[idx.complete] || "");
    if (!complete || complete < WINDOW_START || complete > asOf) continue;
    raw.push({
      taskId,
      siteId,
      title: (row[idx.title] || "").trim(),
      status,
      complete,
    });
  }

  const grouped = new Map();
  for (const row of raw) {
    const key = row.siteId || `task:${row.taskId}`;
    const list = grouped.get(key) || [];
    list.push(row);
    grouped.set(key, list);
  }

  const kept = [];
  const repeats = [];
  for (const [key, list] of grouped) {
    list.sort((a, b) => a.complete - b.complete || a.taskId.localeCompare(b.taskId));
    kept.push(list[0]);
    if (rowIsRepeat(list)) {
      repeats.push({
        siteId: list[0].siteId || key,
        rows: list.length,
        counted: list[0],
        ignored: list.slice(1),
      });
    }
  }
  kept.sort((a, b) => a.complete - b.complete || a.siteId.localeCompare(b.siteId));
  repeats.sort((a, b) => a.siteId.localeCompare(b.siteId, undefined, { numeric: true }));

  const byDay = new Map();
  for (const row of kept) {
    const key = dayKey(row.complete);
    const bucket = byDay.get(key) || { date: new Date(row.complete.getFullYear(), row.complete.getMonth(), row.complete.getDate()), count: 0, friday: 0 };
    bucket.count += 1;
    if (row.complete.getDay() === 5) bucket.friday += 1;
    byDay.set(key, bucket);
  }
  const days = [...byDay.values()].sort((a, b) => a.date - b.date);

  const byWeek = new Map();
  for (const day of days) {
    const start = weekStart(day.date);
    const key = dayKey(start);
    const bucket = byWeek.get(key) || { start, other: 0, friday: 0 };
    bucket.other += day.count - day.friday;
    bucket.friday += day.friday;
    byWeek.set(key, bucket);
  }
  const weeks = [...byWeek.values()].sort((a, b) => a.start - b.start);

  const closed = kept.length;
  const fridayClosed = kept.filter((row) => row.complete.getDay() === 5).length;
  const pending = Math.max(0, TARGET - closed);
  const asOfDay = new Date(asOf.getFullYear(), asOf.getMonth(), asOf.getDate());
  const planStart = addDays(asOfDay, 1);
  const plan = [];
  const skippedFridays = [];
  for (let cursor = new Date(planStart); cursor <= PLAN_END; cursor = addDays(cursor, 1)) {
    if (cursor.getDay() === 5) skippedFridays.push(new Date(cursor));
    else plan.push(new Date(cursor));
  }
  const planDays = plan.length;
  const rate = planDays > 0 ? pending / planDays : pending === 0 ? 0 : Infinity;
  const pace = Number.isFinite(rate) ? Math.ceil(rate - 1e-9) : 0;
  const paceDays = pace > 0 ? Math.ceil(pending / pace) : 0;
  const finish = paceDays > 0 ? plan[paceDays - 1] : null;
  const lastDayNeed = paceDays > 0 ? pending - (paceDays - 1) * pace : 0;
  const lowDays = planDays > 0 ? planDays - (pending % planDays || (pending === 0 ? planDays : 0)) : 0;
  const highDays = planDays > 0 && pending > 0 ? pending % planDays : 0;
  const base = planDays > 0 ? Math.floor(pending / planDays) : 0;

  let running = 0;
  const dayRows = days.map((day) => {
    running += day.count;
    return {
      label: shortDay(day.date),
      full: fullDay(day.date),
      weekday: WEEKDAYS[day.date.getDay()],
      friday: day.date.getDay() === 5,
      count: day.count,
      fridayCount: day.friday,
      other: day.count - day.friday,
      running,
      open: TARGET - running,
    };
  });

  let weekRunning = 0;
  const weekRows = weeks.map((week) => {
    const end = addDays(week.start, 6);
    const shownEnd = end > asOfDay ? asOfDay : end;
    const partial = shownEnd < end;
    weekRunning += week.other + week.friday;
    return {
      label: partial ? `${shortDay(week.start)}–${shortDay(shownEnd)}` : `${shortDay(week.start)}–${shortDay(end)}`,
      range: partial
        ? `${fullDay(week.start)} – ${fullDay(shownEnd)} (week to ${fullDay(end)})`
        : `${fullDay(week.start)} – ${fullDay(end)}`,
      other: week.other,
      friday: week.friday,
      total: week.other + week.friday,
      running: weekRunning,
      partial,
    };
  });

  return {
    asOf,
    fileSaved: fs.statSync(xlsx).mtime,
    rawRows: raw.length,
    closed,
    fridayClosed,
    otherClosed: closed - fridayClosed,
    pending,
    repeats,
    dayRows,
    weekRows,
    planDays,
    skippedFridays,
    rate,
    pace,
    finish,
    lastDayNeed,
    base,
    lowDays: highDays === 0 ? planDays : lowDays,
    highDays,
    saturdays: plan.filter((day) => day.getDay() === 6),
    todayCount: (byDay.get(dayKey(asOf)) || { count: 0 }).count,
  };
}

function rowIsRepeat(list) {
  return list.length > 1;
}

function jsString(value) {
  return JSON.stringify(value);
}

function jsNumbers(values) {
  return `[${values.join(", ")}]`;
}

function renderCanvas(stats) {
  const rateText = formatRate(stats.rate);
  const pct = ((stats.closed / TARGET) * 100).toFixed(1);
  const dayLabels = stats.dayRows.map((row) => row.label);
  const weekLabels = stats.weekRows.map((row) => row.label);
  const repeatLines = stats.repeats.map((item) => {
    const extra = item.ignored
      .map((row) => `${row.taskId} at ${fullDay(row.complete)} ${clock(row.complete)}`)
      .join(", ");
    return `Site ${item.siteId} has ${item.rows} task rows. It counts once, on ${fullDay(item.counted.complete)} ${clock(item.counted.complete)} (${item.counted.taskId}). Left out: ${extra}.`;
  });
  const saturdayText = stats.saturdays.map((day) => shortDay(day)).join(", ") || "none";
  const fridaySkipText = stats.skippedFridays.map((day) => shortDay(day)).join(", ") || "none";
  const finishText = stats.finish
    ? `A flat ${stats.pace} per plan day finishes on ${WEEKDAYS[stats.finish.getDay()]} ${fullDay(stats.finish)}, when ${stats.lastDayNeed} of that day's ${stats.pace} are still needed.`
    : "No plan days remain in December.";
  const splitText =
    stats.pending === 0
      ? "The 250 sites are already closed."
      : stats.highDays === 0
        ? `${stats.planDays} plan days at ${stats.base} land on ${stats.pending}.`
        : `${stats.lowDays} plan days at ${stats.base} and ${stats.highDays} plan days at ${stats.base + 1} also land on ${stats.pending}.`;

  const dateRows = stats.dayRows
    .map((row) => `            [${jsString(row.full)}, ${jsString(row.weekday)}, ${jsString(String(row.count))}, ${jsString(String(row.running))}, ${jsString(String(row.open))}],`)
    .join("\n");
  const dateTones = stats.dayRows.map((row) => (row.friday ? '"info"' : "undefined")).join(", ");
  const weekTable = stats.weekRows
    .map((row) => `            [${jsString(row.range)}, ${jsString(String(row.total))}, ${jsString(String(row.friday))}, ${jsString(String(row.running))}],`)
    .join("\n");
  const repeatTable = stats.repeats
    .map((item) => {
      const extra = item.ignored.map((row) => `${row.taskId} ${clock(row.complete)}`).join("; ");
      return `            [${jsString(item.siteId)}, ${jsString(String(item.rows))}, ${jsString(`${fullDay(item.counted.complete)} ${clock(item.counted.complete)}`)}, ${jsString(extra)}],`;
    })
    .join("\n");

  const repeatBlock = stats.repeats.length
    ? `
      <Stack gap={8}>
        <H2>Repeated site IDs</H2>
        <Text>
          ${repeatLines.join(" ")} Each repeated site ID counts as 1 in the total, in the day it was first closed, and in that week.
        </Text>
        <Table
          headers={["Site ID", "Task rows", "Counted completion", "Later rows left out"]}
          columnAlign={["left", "right", "left", "left"]}
          rows={[
${repeatTable}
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
  H3,
  LineChart,
  Stack,
  Stat,
  Table,
  Text,
  UsageBar,
} from "cursor/canvas";

const TARGET = ${TARGET};
const CLOSED = ${stats.closed};
const PENDING = ${stats.pending};
const PLAN_DAYS = ${stats.planDays};
const RATE = ${Number.isFinite(stats.rate) ? rateText : "0"};

export default function GroundingProgress() {
  return (
    <Stack gap={24}>
      <Stack gap={6}>
        <H1>GI grounding progress</H1>
        <Text tone="secondary">
          Kuwait Ooredoo FMO · Earth Cable Fixing · ${stats.closed} sites closed out of ${TARGET}.
          Each site ID is counted once. Window: 1 Nov 2026 00:00 through ${fullDay(stats.asOf)} ${clock(stats.asOf)} Kuwait time.
          Workbook saved ${fullDay(stats.fileSaved)} ${clock(stats.fileSaved)}. This report rebuilds every day at 7:00 PM.
        </Text>
      </Stack>

      <UsageBar
        total={TARGET}
        topLeftLabel="${stats.closed} of ${TARGET} sites closed (${pct}%)"
        topRightLabel="${stats.pending} sites still open"
        segments={[
          { id: "other", value: ${stats.otherClosed}, color: "green" },
          { id: "friday", value: ${stats.fridayClosed}, color: "yellow" },
        ]}
      />
      <Text size="small" tone="tertiary">
        Green is sites first closed on Sunday–Thursday or Saturday (${stats.otherClosed}). Yellow is sites first closed on Friday (${stats.fridayClosed}). Both count toward the ${stats.closed}. The open stretch is the ${stats.pending} sites still to close.
      </Text>

      <Grid columns={4} gap={16}>
        <Stat value="${stats.closed}" label="Sites closed by this run" tone="success" />
        <Stat value="${stats.pending}" label="Sites still open of ${TARGET}" />
        <Stat value="${rateText}" label="Required per plan day" tone="warning" />
        <Stat value="${stats.planDays}" label="Plan days left in December" />
      </Grid>

      <Callout tone="info" title="Friday closures count. Fridays are left out of the pace.">
        ${stats.fridayClosed} sites were first closed on a Friday, and they stay inside the ${stats.closed} and inside their week totals.
        The pace uses ${stats.planDays} days and leaves out ${fridaySkipText}. Saturdays stay in the plan: ${saturdayText}.
        The run time is the close of the scored day, so the plan starts the next calendar day.
        Today's output is ${stats.todayCount} unique sites first closed on ${shortDay(stats.asOf)}.
      </Callout>
${repeatBlock}

      <Stack gap={8}>
        <H2>Sites closed by date</H2>
        <Text size="small" tone="tertiary">
          Unique sites whose first closure falls on that day. The dashed line is the ${rateText} pace now required on each remaining plan day.
        </Text>
        <BarChart
          categories={${jsString(dayLabels)}}
          stacked
          height={220}
          series={[
            { name: "Closed, other days", data: ${jsNumbers(stats.dayRows.map((row) => row.other))}, tone: "success" },
            { name: "Closed on Friday", data: ${jsNumbers(stats.dayRows.map((row) => row.fridayCount))}, tone: "warning" },
          ]}
          referenceLines={[{ value: RATE, label: "${rateText} pace", tone: "warning" }]}
        />
        <Text size="small" tone="tertiary">
          Horizontal axis: first completion date. Vertical axis: sites closed that day. Days with no first closure are omitted. Task rows in the window before de-duplication: ${stats.rawRows}.
        </Text>
        <Table
          headers={["Date", "Weekday", "Sites closed", "Running total", "Still open of ${TARGET}"]}
          columnAlign={["left", "left", "right", "right", "right"]}
          striped
          stickyHeader
          rowTone={[${dateTones}]}
          rows={[
${dateRows}
          ]}
        />
        <Text size="small" tone="tertiary">
          Friday rows are marked. A site with several task rows is listed only on the day of its earliest completion inside the window.
        </Text>
      </Stack>

      <Stack gap={8}>
        <H2>Running total</H2>
        <LineChart
          categories={${jsString(dayLabels)}}
          height={200}
          series={[{ name: "Cumulative sites closed", data: ${jsNumbers(stats.dayRows.map((row) => row.running))}, tone: "success" }]}
          fill
        />
        <Text size="small" tone="tertiary">
          Horizontal axis: first completion date. Vertical axis: cumulative unique sites closed, from the first scored day through ${fullDay(stats.asOf)} ${clock(stats.asOf)}.
        </Text>
      </Stack>

      <Stack gap={8}>
        <H2>Sites closed by week</H2>
        <Text size="small" tone="tertiary">
          Weeks run Sunday through Saturday. A Friday first-closure sits inside that week total. The current week stops at the run time.
        </Text>
        <BarChart
          categories={${jsString(weekLabels)}}
          stacked
          height={200}
          showValues
          series={[
            { name: "Closed, other days", data: ${jsNumbers(stats.weekRows.map((row) => row.other))}, tone: "success" },
            { name: "Closed on Friday", data: ${jsNumbers(stats.weekRows.map((row) => row.friday))}, tone: "warning" },
          ]}
        />
        <Text size="small" tone="tertiary">
          Horizontal axis: week. Vertical axis: unique sites closed.
        </Text>
        <Table
          headers={["Week (Sun–Sat)", "Sites closed", "Of which Friday", "Running total"]}
          columnAlign={["left", "right", "right", "right"]}
          rows={[
${weekTable}
          ]}
        />
      </Stack>

      <Divider />

      <Stack gap={8}>
        <H2>Pace to clear the remaining ${stats.pending} by 31 Dec</H2>
        <Text>
          ${stats.pending} ÷ ${stats.planDays} plan days = ${rateText} sites per plan day. ${splitText} ${finishText}
        </Text>
        <Grid columns={3} gap={16}>
          <Stat value="${stats.pending}" label="Sites still to close" />
          <Stat value="${stats.planDays}" label="Days in the plan" />
          <Stat value="${rateText}" label="Average sites per plan day" tone="warning" />
        </Grid>
        <H3>How the ${stats.planDays} days are counted</H3>
        <Table
          headers={["Rule", "What it does to the rate"]}
          rows={[
            ["Scored through", "${fullDay(stats.asOf)} ${clock(stats.asOf)}"],
            ["Plan window", "${stats.planDays ? planStartFrom(stats) + " through " + fullDay(PLAN_END) : "No days left"}"],
            ["Fridays left out", ${jsString(fridaySkipText)}],
            ["Plan days", "${stats.planDays}"],
            ["Saturdays kept in", ${jsString(saturdayText)}],
            ["Required average", "${stats.pending} ÷ ${stats.planDays} = ${rateText} sites"],
          ]}
        />
        <Text size="small" tone="tertiary">
          The same workbook is scored again every day at 7:00 PM. Each run keeps completions from 1 Nov 2026 00:00 through that run's date and time, and counts each site ID once.
        </Text>
      </Stack>
    </Stack>
  );
}
`;
}

function planStartFrom(stats) {
  const asOfDay = new Date(stats.asOf.getFullYear(), stats.asOf.getMonth(), stats.asOf.getDate());
  return fullDay(addDays(asOfDay, 1));
}

function writePhone(stats) {
  const dash = path.join(root, "dashboard");
  fs.mkdirSync(dash, { recursive: true });
  const payload = {
    generatedAt: `${fullDay(stats.asOf)} ${clock(stats.asOf)}`,
    windowLabel: `1 Nov 2026 00:00 – ${fullDay(stats.asOf)} ${clock(stats.asOf)}`,
    fileSaved: `${fullDay(stats.fileSaved)} ${clock(stats.fileSaved)}`,
    target: TARGET,
    closed: stats.closed,
    pending: stats.pending,
    fridayClosed: stats.fridayClosed,
    otherClosed: stats.otherClosed,
    rawRows: stats.rawRows,
    planDays: stats.planDays,
    rate: formatRate(stats.rate),
    pace: stats.pace,
    finish: stats.finish ? `${WEEKDAYS[stats.finish.getDay()]} ${fullDay(stats.finish)}` : "",
    lastDayNeed: stats.lastDayNeed,
    base: stats.base,
    lowDays: stats.lowDays,
    highDays: stats.highDays,
    planStart: planStartFrom(stats),
    fridaysLeft: stats.skippedFridays.map(shortDay),
    saturdays: stats.saturdays.map(shortDay),
    today: stats.todayCount,
    todayLabel: shortDay(stats.asOf),
    days: stats.dayRows.map((row) => ({
      label: row.label,
      full: row.full,
      weekday: row.weekday,
      friday: row.friday,
      count: row.count,
      running: row.running,
      open: row.open,
    })),
    weeks: stats.weekRows.map((row) => ({
      label: row.label,
      range: row.range,
      total: row.total,
      friday: row.friday,
      other: row.other,
      running: row.running,
    })),
    repeats: stats.repeats.map((item) => ({
      siteId: item.siteId,
      rows: item.rows,
      counted: `${fullDay(item.counted.complete)} ${clock(item.counted.complete)}`,
      taskId: item.counted.taskId,
      ignored: item.ignored.map((row) => `${row.taskId} ${fullDay(row.complete)} ${clock(row.complete)}`),
    })),
  };
  fs.writeFileSync(path.join(dash, "data.json"), JSON.stringify(payload, null, 2));
  fs.writeFileSync(path.join(dash, "dashboard-data.js"), `window.DASHBOARD_DATA = ${JSON.stringify(payload)};\n`);
  const alert = {
    generatedAt: payload.generatedAt,
    closed: payload.closed,
    pending: payload.pending,
    rate: payload.rate,
    planDays: payload.planDays,
    today: payload.today,
    todayLabel: payload.todayLabel,
  };
  fs.writeFileSync(path.join(dash, "alert-data.js"), `window.ALERT_DATA = ${JSON.stringify(alert)};\n`);
  fs.writeFileSync(
    path.join(dash, "ntfy-title.txt"),
    `GI GROUNDING · TODAY ${alert.today} · ${alert.closed} closed · ${alert.pending} open · ${alert.rate}/day · ${alert.planDays} days\n`,
  );
  fs.writeFileSync(
    path.join(dash, "ntfy-body.txt"),
    `Today ${alert.todayLabel}: ${alert.today}\n${alert.closed} closed\n${alert.pending} still open\n${alert.rate} per plan day\n${alert.planDays} plan days left\n`,
  );
  fs.writeFileSync(
    path.join(dash, "alert.txt"),
    `GI GROUNDING · TODAY ${alert.today} · ${alert.closed} CLOSED · ${alert.pending} STILL OPEN · ${alert.rate} PER PLAN DAY · ${alert.planDays} PLAN DAYS`,
  );
  const docs = path.join(root, "docs");
  fs.mkdirSync(docs, { recursive: true });
  for (const name of ["index.html", "alert.html", "alert.txt", "pin-gate.js", "pin.js", "dashboard-data.js", "alert-data.js", "data.json", "sw.js", "manifest.webmanifest", "404.html", "icon-192.png", "icon-512.png"]) {
    const from = path.join(dash, name);
    if (fs.existsSync(from)) fs.copyFileSync(from, path.join(docs, name));
  }
}

function main() {
  const asOf = new Date();
  const stats = analyze(asOf);
  fs.mkdirSync(path.dirname(canvasPath), { recursive: true });
  fs.writeFileSync(canvasPath, renderCanvas(stats));
  writePhone(stats);
  const summary = {
    ranAt: asOf.toISOString(),
    windowStart: "2026-11-01 00:00:00",
    windowEnd: `${dayKey(asOf)} ${clock(asOf)}:00`.replace(/:00$/, `:${String(asOf.getSeconds()).padStart(2, "0")}`),
    taskRowsInWindow: stats.rawRows,
    uniqueSites: stats.closed,
    repeatedSites: stats.repeats.map((item) => ({
      siteId: item.siteId,
      taskRows: item.rows,
      countedTask: item.counted.taskId,
      countedAt: `${dayKey(item.counted.complete)} ${clock(item.counted.complete)}`,
    })),
    pending: stats.pending,
    fridaySites: stats.fridayClosed,
    planDays: stats.planDays,
    requiredPerPlanDay: Number.isFinite(stats.rate) ? Math.round(stats.rate * 100) / 100 : null,
    canvas: canvasPath,
  };
  summary.windowEnd = `${dayKey(asOf)} ${clock(asOf)}:${String(asOf.getSeconds()).padStart(2, "0")}`;
  fs.writeFileSync(reportPath, JSON.stringify(summary, null, 2));
  log(
    `sites=${stats.closed} pending=${stats.pending} today=${stats.todayCount} repeats=${stats.repeats.length} planDays=${stats.planDays} rate=${formatRate(stats.rate)}`,
  );
}

main();
