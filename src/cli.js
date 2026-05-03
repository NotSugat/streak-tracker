const fs = require("node:fs");
const path = require("node:path");
const { spawnSync } = require("node:child_process");

const DEFAULT_TEMPLATE = path.resolve(__dirname, "..", "Streak Tracker.xlsx");
const DEFAULT_OUTPUT_DIR = "output";
const DAY_COLUMNS = [
  "B",
  "C",
  "D",
  "E",
  "F",
  "G",
  "H",
  "I",
  "J",
  "K",
  "L",
  "M",
  "N",
  "O",
  "P",
  "Q",
  "R",
  "S",
  "T",
  "U",
  "V",
  "W",
  "X",
  "Y",
  "Z",
  "AA",
  "AB",
  "AC",
  "AD",
  "AE",
  "AF",
];
const DATE_ROWS = [2, 10];
const WEEKDAY_ROWS = [3, 11];
const HEADER_DATE_CELL = "A1";
const TITLE_CELL = "A9";
const LAST_TEMPLATE_ROW = 24;
const WEEKDAY_LABELS = ["S", "M", "T", "W", "TH", "F", "Sa"];
const HELP_TEXT = `Usage:
  streak-tracker --month YYYY-MM
  streak-tracker --current
  streak-tracker --start-date YYYY-MM-DD --days N

Options:
  -h, --help             Show this help message and exit
  --month YYYY-MM        Generate the full selected calendar month
  --current              Use today's date as the start date and generate 30 days
  --start-date YYYY-MM-DD
                         Generate from a specific start date. Requires --days
  --days N               Number of days for --start-date mode. Must be 1-31
  --template PATH        Path to the XLSX template
  --output-dir PATH      Output directory. Defaults to ./output
  --name NAME            Base name for generated files, without extension

Examples:
  streak-tracker --month 2025-06
  streak-tracker --current
  streak-tracker --start-date 2025-01-30 --days 30
  streak-tracker --month 2025-06 --output-dir ./files --name june-streak`;

function main() {
  const config = parseArgs(process.argv.slice(2));
  fs.mkdirSync(config.outputDir, { recursive: true });

  const xlsxPath = path.join(config.outputDir, `${config.outputName}.xlsx`);
  return applyAndExport(config, xlsxPath).then((pdfPath) => {
    console.log(`Generated XLSX: ${xlsxPath}`);
    console.log(`Generated PDF: ${pdfPath}`);
  });
}

function parseArgs(argv) {
  if (argv.includes("-h") || argv.includes("--help")) {
    console.log(HELP_TEXT);
    process.exit(0);
  }

  const options = readOptions(argv);
  const template = path.resolve(options.template || DEFAULT_TEMPLATE);
  const outputDir = path.resolve(options.outputDir || path.join(process.cwd(), DEFAULT_OUTPUT_DIR));

  if (!fs.existsSync(template)) {
    throw new Error(`Template file not found: ${template}`);
  }

  const modes = [options.month ? "month" : null, options.current ? "current" : null, options.startDate ? "start-date" : null].filter(Boolean);
  if (modes.length !== 1) {
    throw new Error("Use exactly one mode: --month, --current, or --start-date with --days.");
  }

  if (options.month) {
    if (options.days !== undefined) {
      throw new Error("--days cannot be used together with --month.");
    }
    const dates = generateMonthDates(options.month);
    return {
      template,
      outputDir,
      outputName: sanitizeOutputName(options.name || `streak-tracker-${options.month}`),
      dates,
    };
  }

  if (options.current) {
    if (options.days !== undefined) {
      throw new Error("--days cannot be used together with --current.");
    }
    const today = currentLocalDateUtc();
    const dates = generateConsecutiveDates(today, 30);
    return {
      template,
      outputDir,
      outputName: sanitizeOutputName(options.name || `streak-tracker-${formatDate(today)}-30-days`),
      dates,
    };
  }

  if (options.days === undefined) {
    throw new Error("--days is required when using --start-date.");
  }

  const dates = generateRangeDates(options.startDate, options.days);
  return {
    template,
    outputDir,
    outputName: sanitizeOutputName(
      options.name || `streak-tracker-${options.startDate}-${options.days}-days`
    ),
    dates,
  };
}

function readOptions(argv) {
  const options = {};

  for (let index = 0; index < argv.length; index += 1) {
    const arg = argv[index];

    switch (arg) {
      case "--month":
        options.month = requireValue(argv, ++index, "--month");
        break;
      case "--current":
        options.current = true;
        break;
      case "--start-date":
        options.startDate = requireValue(argv, ++index, "--start-date");
        break;
      case "--days":
        options.days = parseInteger(requireValue(argv, ++index, "--days"), "--days");
        break;
      case "--template":
        options.template = requireValue(argv, ++index, "--template");
        break;
      case "--output-dir":
        options.outputDir = requireValue(argv, ++index, "--output-dir");
        break;
      case "--name":
        options.name = requireValue(argv, ++index, "--name");
        break;
      default:
        throw new Error(`Unknown argument: ${arg}\n\n${HELP_TEXT}`);
    }
  }

  return options;
}

function requireValue(argv, index, flag) {
  const value = argv[index];
  if (!value || value.startsWith("--")) {
    throw new Error(`Missing value for ${flag}.`);
  }
  return value;
}

function parseInteger(value, flag) {
  const parsed = Number.parseInt(value, 10);
  if (!Number.isInteger(parsed)) {
    throw new Error(`${flag} must be a whole number.`);
  }
  return parsed;
}

function generateMonthDates(monthText) {
  const match = /^(\d{4})-(\d{2})$/.exec(monthText);
  if (!match) {
    throw new Error(`Invalid month "${monthText}". Expected YYYY-MM.`);
  }

  const year = Number.parseInt(match[1], 10);
  const month = Number.parseInt(match[2], 10);
  if (month < 1 || month > 12) {
    throw new Error(`Invalid month "${monthText}". Expected YYYY-MM.`);
  }

  const daysInMonth = new Date(Date.UTC(year, month, 0)).getUTCDate();
  return Array.from({ length: daysInMonth }, (_, offset) =>
    new Date(Date.UTC(year, month - 1, offset + 1))
  );
}

function generateRangeDates(startDateText, days) {
  if (days < 1 || days > 31) {
    throw new Error("--days must be between 1 and 31.");
  }

  const start = parseIsoDate(startDateText);
  return generateConsecutiveDates(start, days);
}

function generateConsecutiveDates(start, days) {
  return Array.from({ length: days }, (_, offset) => addDays(start, offset));
}

function parseIsoDate(value) {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
  if (!match) {
    throw new Error(`Invalid start date "${value}". Expected YYYY-MM-DD.`);
  }

  const year = Number.parseInt(match[1], 10);
  const month = Number.parseInt(match[2], 10);
  const day = Number.parseInt(match[3], 10);
  const parsed = new Date(Date.UTC(year, month - 1, day));

  if (
    parsed.getUTCFullYear() !== year ||
    parsed.getUTCMonth() !== month - 1 ||
    parsed.getUTCDate() !== day
  ) {
    throw new Error(`Invalid start date "${value}". Expected YYYY-MM-DD.`);
  }

  return parsed;
}

function currentLocalDateUtc() {
  const now = new Date();
  return new Date(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()));
}

function addDays(value, count) {
  const next = new Date(value.getTime());
  next.setUTCDate(next.getUTCDate() + count);
  return next;
}

function formatDate(value) {
  return [
    value.getUTCFullYear(),
    String(value.getUTCMonth() + 1).padStart(2, "0"),
    String(value.getUTCDate()).padStart(2, "0"),
  ].join("-");
}

function sanitizeOutputName(value) {
  const trimmed = value.trim();
  if (!trimmed) {
    throw new Error("Output name cannot be empty.");
  }

  return trimmed.replace(/[^A-Za-z0-9._-]/g, "-");
}

async function applyAndExport(config, xlsxPath) {
  await applyDatesToWorkbook(config.template, xlsxPath, config.dates);
  return convertToPdf(xlsxPath, config.outputDir);
}

async function applyDatesToWorkbook(templatePath, outputPath, dates) {
  let ExcelJS;
  try {
    ExcelJS = require("exceljs");
  } catch (error) {
    throw new Error("Missing dependency: exceljs. Run `npm install` first.");
  }

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(templatePath);
  const worksheet = workbook.worksheets[0];
  const centeredAlignment = { horizontal: "center", vertical: "middle" };
  const lastUsedColumn = DAY_COLUMNS[dates.length - 1];

  DAY_COLUMNS.forEach((column, index) => {
    const dateValue = dates[index];
    const columnRef = worksheet.getColumn(column);

    if (dateValue) {
      const weekdayLabel = WEEKDAY_LABELS[dateValue.getUTCDay()];
      columnRef.hidden = false;

      DATE_ROWS.forEach((row) => {
        const cell = worksheet.getCell(`${column}${row}`);
        cell.value = dateValue.getUTCDate();
        cell.alignment = centeredAlignment;
      });

      WEEKDAY_ROWS.forEach((row) => {
        const cell = worksheet.getCell(`${column}${row}`);
        cell.value = weekdayLabel;
        cell.alignment = centeredAlignment;
      });
    } else {
      columnRef.hidden = true;

      [...DATE_ROWS, ...WEEKDAY_ROWS].forEach((row) => {
        const cell = worksheet.getCell(`${column}${row}`);
        cell.value = null;
        cell.alignment = centeredAlignment;
      });
    }
  });

  worksheet.getCell(HEADER_DATE_CELL).value = dates[0];
  worksheet.getCell(TITLE_CELL).value = `${dates.length} Days Dashboard`;
  worksheet.pageSetup.printArea = `A1:${lastUsedColumn}${LAST_TEMPLATE_ROW}`;
  await workbook.xlsx.writeFile(outputPath);
}

function convertToPdf(xlsxPath, outputDir) {
  const command = process.platform === "win32" ? "soffice" : "libreoffice";
  const fallbackCommand = process.platform === "win32" ? "libreoffice" : "soffice";

  let result = spawnSync(command, [
    "--headless",
    "--convert-to",
    "pdf",
    "--outdir",
    outputDir,
    xlsxPath,
  ], { encoding: "utf8" });

  if (result.error && result.error.code === "ENOENT") {
    result = spawnSync(fallbackCommand, [
      "--headless",
      "--convert-to",
      "pdf",
      "--outdir",
      outputDir,
      xlsxPath,
    ], { encoding: "utf8" });
  }

  if (result.error && result.error.code === "ENOENT") {
    throw new Error("LibreOffice is required for PDF export but was not found in PATH.");
  }

  if (result.status !== 0) {
    const details = (result.stderr || result.stdout || "Unknown LibreOffice conversion error.").trim();
    throw new Error(`PDF conversion failed: ${details}`);
  }

  const pdfPath = path.join(outputDir, `${path.parse(xlsxPath).name}.pdf`);
  if (!fs.existsSync(pdfPath)) {
    throw new Error(`PDF conversion reported success but no file was created: ${pdfPath}`);
  }

  return pdfPath;
}

module.exports = {
  main,
};
