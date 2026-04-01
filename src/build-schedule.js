const fs = require("fs");
const path = require("path");
const XLSX = require("xlsx");

const DEFAULT_TIMETABLE = "/Users/geoffpatterson/Documents/GAR/Timetable 180226.xls";
const DEFAULT_STOCK_REPORT = "/Users/geoffpatterson/Documents/GAR/StocksRep.xlsx";

function printHelp() {
  console.log(`
Usage:
  npm run build-schedule -- [options]

Options:
  --timetable <path>     Existing timetable workbook.
  --stock-report <path>  Stocktakes Report export workbook.
  --output-dir <path>    Folder for generated files. Defaults to ./output
  --date <YYYY-MM-DD>    Schedule date to stamp into the new tab. Defaults to today.
  --help                 Show this help text.
`);
}

function parseArgs(argv) {
  const args = {
    timetable: DEFAULT_TIMETABLE,
    stockReport: DEFAULT_STOCK_REPORT,
    outputDir: path.resolve(process.cwd(), "output"),
    date: formatIsoDate(new Date()),
  };

  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg === "--help") {
      args.help = true;
      continue;
    }
    if (arg === "--timetable") {
      args.timetable = argv[++i];
      continue;
    }
    if (arg === "--stock-report") {
      args.stockReport = argv[++i];
      continue;
    }
    if (arg === "--output-dir") {
      args.outputDir = path.resolve(argv[++i]);
      continue;
    }
    if (arg === "--date") {
      args.date = argv[++i];
      continue;
    }
    throw new Error(`Unknown argument: ${arg}`);
  }

  return args;
}

function formatIsoDate(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function parseUserDate(value) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) {
    throw new Error(`Expected YYYY-MM-DD date, received "${value}"`);
  }
  return new Date(`${value}T00:00:00`);
}

function toExcelDateCell(date) {
  return date instanceof Date && !Number.isNaN(date.getTime()) ? date : "";
}

function normalizeOutletName(value) {
  return String(value || "").trim().toLowerCase();
}

function ensureFileExists(filePath, label) {
  if (!fs.existsSync(filePath)) {
    throw new Error(`${label} not found: ${filePath}`);
  }
}

function readWorkbook(filePath) {
  return XLSX.readFile(filePath, { cellDates: true, dense: true });
}

function readSheetRows(sheet) {
  return XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    raw: true,
    defval: "",
    blankrows: false,
  });
}

function parseExcelDate(value) {
  if (!value) {
    return null;
  }

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return stripTime(value);
  }

  if (typeof value === "number") {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (!parsed) {
      return null;
    }
    return new Date(parsed.y, parsed.m - 1, parsed.d);
  }

  if (typeof value === "string") {
    const trimmed = value.trim();
    if (!trimmed) {
      return null;
    }

    const direct = new Date(trimmed);
    if (!Number.isNaN(direct.getTime())) {
      return stripTime(direct);
    }

    const dayMonthYear = trimmed.match(/^(\d{1,2})[-/](\d{1,2}|[A-Za-z]{3,9})[-/](\d{2,4})$/);
    if (dayMonthYear) {
      const [, dayRaw, monthRaw, yearRaw] = dayMonthYear;
      const year = yearRaw.length === 2 ? 2000 + Number(yearRaw) : Number(yearRaw);
      const month = parseMonth(monthRaw);
      const day = Number(dayRaw);
      if (month !== null) {
        return new Date(year, month, day);
      }
    }
  }

  return null;
}

function parseMonth(value) {
  if (/^\d+$/.test(value)) {
    return Number(value) - 1;
  }

  const lookup = {
    jan: 0,
    january: 0,
    feb: 1,
    february: 1,
    mar: 2,
    march: 2,
    apr: 3,
    april: 3,
    may: 4,
    jun: 5,
    june: 5,
    jul: 6,
    july: 6,
    aug: 7,
    august: 7,
    sep: 8,
    sept: 8,
    september: 8,
    oct: 9,
    october: 9,
    nov: 10,
    november: 10,
    dec: 11,
    december: 11,
  };

  return Object.prototype.hasOwnProperty.call(lookup, value.toLowerCase()) ? lookup[value.toLowerCase()] : null;
}

function stripTime(date) {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate());
}

function addDays(date, days) {
  const result = new Date(date);
  result.setDate(result.getDate() + days);
  return stripTime(result);
}

function addMonths(date, months) {
  const result = new Date(date);
  const originalDay = result.getDate();
  result.setMonth(result.getMonth() + months);
  if (result.getDate() < originalDay) {
    result.setDate(0);
  }
  return stripTime(result);
}

function getLatestScheduleSheet(workbook) {
  const candidates = workbook.SheetNames.filter((name) => /outlets report/i.test(name));
  if (!candidates.length) {
    throw new Error("No timetable sheets matching 'Outlets Report' were found.");
  }

  const ranked = candidates.map((name, index) => {
    const rows = readSheetRows(workbook.Sheets[name]);
    const stampedDate = parseExcelDate(rows[0]?.[2]) || parseExcelDate(rows[0]?.[1]) || null;
    const sequence = Number((name.match(/\((\d+)\)/) || [])[1] || 0);
    return { name, index, stampedDate, sequence };
  });

  ranked.sort((a, b) => {
    const aDate = a.stampedDate ? a.stampedDate.getTime() : -1;
    const bDate = b.stampedDate ? b.stampedDate.getTime() : -1;
    if (aDate !== bDate) {
      return aDate - bDate;
    }
    if (a.sequence !== b.sequence) {
      return a.sequence - b.sequence;
    }
    return a.index - b.index;
  });

  return ranked[ranked.length - 1];
}

function extractCommentsMap(sheet) {
  const rows = readSheetRows(sheet);
  const commentsMap = new Map();

  for (let rowIndex = 3; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex];
    const outletName = row?.[1];
    if (!outletName) {
      continue;
    }

    const comments = row?.[7] || "";
    commentsMap.set(normalizeOutletName(outletName), comments);
  }

  return commentsMap;
}

function loadStockRows(stockReportPath) {
  const workbook = readWorkbook(stockReportPath);
  const worksheet = workbook.Sheets[workbook.SheetNames[0]];
  const jsonRows = XLSX.utils.sheet_to_json(worksheet, {
    raw: true,
    defval: "",
  });

  return jsonRows
    .filter((row) => row.OutletName)
    .map((row) => ({
      outletName: String(row.OutletName).trim(),
      telephone: String(row.Telephone || "").trim(),
      period: String(row.Period || "").replace(/\r/g, "\n").trim(),
      liquorDate: parseExcelDate(row.LiquorDate),
    }));
}

function computeDueDate(liquorDate, periodText) {
  if (!liquorDate) {
    return { dueDate: null, intervalValue: "", intervalType: "unknown" };
  }

  const normalized = String(periodText || "").replace(/\s+/g, " ").trim().toLowerCase();
  if (!normalized) {
    return { dueDate: null, intervalValue: "", intervalType: "unknown" };
  }

  const weeklyMatch = normalized.match(/(\d+)\s*(?:\/\s*\d+\s*)?week(?:ly|s)?/i);
  if (weeklyMatch) {
    const weeks = Number(weeklyMatch[1]);
    return {
      dueDate: addDays(liquorDate, weeks * 7),
      intervalValue: weeks * 7,
      intervalType: "days",
    };
  }

  const monthlyMatch = normalized.match(/(\d+)\s*month(?:ly|s)?/i);
  if (monthlyMatch) {
    const months = Number(monthlyMatch[1]);
    return {
      dueDate: addMonths(liquorDate, months),
      intervalValue: "",
      intervalType: "months",
    };
  }

  if (normalized.includes("monthly")) {
    return {
      dueDate: addMonths(liquorDate, 1),
      intervalValue: "",
      intervalType: "months",
    };
  }

  if (normalized.includes("annual") || normalized.includes("annually")) {
    return {
      dueDate: addMonths(liquorDate, 12),
      intervalValue: "",
      intervalType: "months",
    };
  }

  return { dueDate: null, intervalValue: "", intervalType: "unknown" };
}

function buildScheduleRows(stockRows, commentsMap) {
  const warnings = [];

  const scheduleRows = stockRows.map((row) => {
    const due = computeDueDate(row.liquorDate, row.period);
    if (!due.dueDate) {
      warnings.push(`No due-date rule matched for "${row.outletName}" with period "${row.period}"`);
    }

    return {
      outletName: row.outletName,
      telephone: row.telephone,
      period: row.period,
      liquorDate: row.liquorDate,
      intervalDays: due.intervalType === "days" ? due.intervalValue : "",
      dueDate: due.dueDate,
      comments: commentsMap.get(normalizeOutletName(row.outletName)) || "",
    };
  });

  scheduleRows.sort((a, b) => {
    const aTime = a.dueDate ? a.dueDate.getTime() : Number.MAX_SAFE_INTEGER;
    const bTime = b.dueDate ? b.dueDate.getTime() : Number.MAX_SAFE_INTEGER;
    if (aTime !== bTime) {
      return aTime - bTime;
    }
    return a.outletName.localeCompare(b.outletName);
  });

  scheduleRows.forEach((row, index) => {
    row.sequence = index + 1;
  });

  return { scheduleRows, warnings };
}

function buildWorksheet(scheduleDate, rows) {
  const headerRows = [
    ["", "SCHEDULE", scheduleDate],
    [],
    ["", "OutletName", "", "Period", "Liquor Date", "", "Stocktake Date Due", "Comments"],
  ];

  const bodyRows = rows.map((row) => [
    row.sequence,
    row.outletName,
    row.telephone,
    row.period,
    toExcelDateCell(row.liquorDate),
    row.intervalDays,
    toExcelDateCell(row.dueDate),
    row.comments,
  ]);

  const sheet = XLSX.utils.aoa_to_sheet([...headerRows, ...bodyRows]);
  sheet["!cols"] = [
    { wch: 6 },
    { wch: 32 },
    { wch: 22 },
    { wch: 56 },
    { wch: 14 },
    { wch: 10 },
    { wch: 18 },
    { wch: 48 },
  ];
  sheet["!autofilter"] = { ref: `A3:H${rows.length + 3}` };

  const dateCells = ["C1"];
  for (let rowNumber = 4; rowNumber <= rows.length + 3; rowNumber += 1) {
    dateCells.push(`E${rowNumber}`, `G${rowNumber}`);
  }

  for (const ref of dateCells) {
    if (sheet[ref] && sheet[ref].v) {
      sheet[ref].z = "d-mmm-yy";
    }
  }

  return sheet;
}

function buildEmailQueue(rows) {
  const queueRows = [
    [
      "OutletName",
      "Telephone",
      "ProposedDate",
      "Period",
      "Comments",
      "EmailSubject",
      "EmailBody",
    ],
  ];

  for (const row of rows) {
    const proposedDate = row.dueDate ? formatDisplayDate(row.dueDate) : "";
    const subject = `Next stocktake date for ${row.outletName}`;
    const body = [
      `Hi,`,
      ``,
      `Your next proposed stocktake date is ${proposedDate || "[confirm date]"}.`,
      ``,
      `Please let us know if that date works for you.`,
      ``,
      `Regards,`,
    ].join("\n");

    queueRows.push([
      row.outletName,
      row.telephone,
      proposedDate,
      row.period,
      row.comments,
      subject,
      body,
    ]);
  }

  return XLSX.utils.aoa_to_sheet(queueRows);
}

function formatDisplayDate(date) {
  return date.toLocaleDateString("en-GB", {
    day: "2-digit",
    month: "short",
    year: "numeric",
  });
}

function getNextSheetName(workbook) {
  const matches = workbook.SheetNames
    .map((name) => Number((name.match(/Outlets Report\s*\((\d+)\)/i) || [])[1] || 0))
    .filter(Boolean);
  const nextNumber = (matches.length ? Math.max(...matches) : 0) + 1;
  return `Outlets Report (${nextNumber})`;
}

function ensureOutputDir(outputDir) {
  fs.mkdirSync(outputDir, { recursive: true });
}

function writeOutputs(baseWorkbook, newSheetName, scheduleSheet, emailQueueSheet, outputDir, scheduleDate, warnings) {
  ensureOutputDir(outputDir);
  baseWorkbook.Sheets[newSheetName] = scheduleSheet;
  baseWorkbook.SheetNames.push(newSheetName);

  const queueSheetName = `Email Queue ${formatIsoDate(scheduleDate)}`;
  if (!baseWorkbook.SheetNames.includes(queueSheetName)) {
    baseWorkbook.Sheets[queueSheetName] = emailQueueSheet;
    baseWorkbook.SheetNames.push(queueSheetName);
  }

  const datedStem = `Timetable ${formatIsoDate(scheduleDate)}`;
  const workbookPath = path.join(outputDir, `${datedStem}.xlsx`);
  const warningsPath = path.join(outputDir, `${datedStem} warnings.txt`);
  const csvPath = path.join(outputDir, `${datedStem} Email Queue.csv`);

  XLSX.writeFile(baseWorkbook, workbookPath, { bookType: "xlsx" });

  const emailQueueCsv = XLSX.utils.sheet_to_csv(emailQueueSheet);
  fs.writeFileSync(csvPath, emailQueueCsv, "utf8");

  const warningBody = warnings.length ? warnings.join("\n") : "No warnings.";
  fs.writeFileSync(warningsPath, warningBody, "utf8");

  return { workbookPath, warningsPath, csvPath, queueSheetName };
}

function main() {
  const args = parseArgs(process.argv.slice(2));
  if (args.help) {
    printHelp();
    return;
  }

  ensureFileExists(args.timetable, "Timetable workbook");
  ensureFileExists(args.stockReport, "Stock report workbook");

  const scheduleDate = parseUserDate(args.date);
  const timetableWorkbook = readWorkbook(args.timetable);
  const latestSheetMeta = getLatestScheduleSheet(timetableWorkbook);
  const latestSheet = timetableWorkbook.Sheets[latestSheetMeta.name];
  const commentsMap = extractCommentsMap(latestSheet);
  const stockRows = loadStockRows(args.stockReport);
  const { scheduleRows, warnings } = buildScheduleRows(stockRows, commentsMap);
  const newSheetName = getNextSheetName(timetableWorkbook);
  const scheduleSheet = buildWorksheet(scheduleDate, scheduleRows);
  const emailQueueSheet = buildEmailQueue(scheduleRows);
  const outputs = writeOutputs(
    timetableWorkbook,
    newSheetName,
    scheduleSheet,
    emailQueueSheet,
    args.outputDir,
    scheduleDate,
    warnings,
  );

  console.log(`Latest timetable tab: ${latestSheetMeta.name}`);
  console.log(`New timetable tab: ${newSheetName}`);
  console.log(`Schedule rows: ${scheduleRows.length}`);
  console.log(`Workbook written: ${outputs.workbookPath}`);
  console.log(`Email queue CSV: ${outputs.csvPath}`);
  console.log(`Warnings file: ${outputs.warningsPath}`);
  console.log(`Email queue sheet: ${outputs.queueSheetName}`);
  if (warnings.length) {
    console.log(`Warnings: ${warnings.length}`);
  }
}

main();
