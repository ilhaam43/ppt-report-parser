interface NativeTablePayload {
  headers: string[];
  rows: string[][];
}

interface ReportPptPayloadV2 {
  schema_version: string;
  report_type: string;
  period_label: string;
  period_short: string;
  week_label: string;
  output_file_name: string;
  kpi: {
    total_ticket: number;
    ticket_down: number;
    ticket_others: number;
    mttr_gross: number;
    average_pending: number;
    mttr_all: number;
    mttr_down: number;
    travel_time: number;
  };
  sla: {
    average_mttr: number;
    resolution_achievement: number;
    regular_update_achievement: number;
    total_achievement: number;
    ticket_comply: string;
  };
  narrative: {
    operational_concern: string;
    improvement: string;
  };
  charts: {
    ticket_category: string;
    travel_category: string;
    trend_all: string;
    trend_down: string;
    long_contributor: string;
    average_contributor: string;
  };
  table_data: {
    all_ticket: NativeTablePayload;
    down_ticket: NativeTablePayload;
    long_contributor: NativeTablePayload;
    pending_category: NativeTablePayload;
    travel_summary: NativeTablePayload;
    sla_summary: NativeTablePayload;
    top10: NativeTablePayload;
  };
}

function main(
  workbook: ExcelScript.Workbook,
  periodLabel: string,
  periodShort: string,
  weekLabel: string,
  outputFileName: string
): string {
  const chartSheet: ExcelScript.Worksheet = requireWorksheet(workbook, "Chart");
  const slaSheet: ExcelScript.Worksheet = requireWorksheet(workbook, "SLA");
  const top10Sheet: ExcelScript.Worksheet = resolveTop10Sheet(workbook);

  workbook
    .getApplication()
    .calculate(ExcelScript.CalculationType.full);

  const chartLastRow: number = getLastUsedRow(chartSheet);
  const slaLastRow: number = getLastUsedRow(slaSheet);
  const top10LastRow: number = getLastUsedRow(top10Sheet);

  // Posisi tabel berubah mengikuti jumlah hari/minggu pada report. Cari header
  // berdasarkan label sehingga script yang sama aman untuk weekly, monthly,
  // custom weekly, dan custom monthly.
  const allPerformanceHeaderRow: number = findRowByAliases(
    chartSheet,
    "A",
    ["Periode", "Period"],
    1,
    chartLastRow
  );
  const downPerformanceHeaderRow: number = findRowByAliases(
    chartSheet,
    "G",
    ["Periode", "Period"],
    1,
    chartLastRow
  );
  const longContributorHeaderRow: number = findRowByAliases(
    chartSheet,
    "A",
    ["Long TT Contributor"],
    1,
    chartLastRow
  );
  const pendingCategoryHeaderRow: number = findRowByAliases(
    chartSheet,
    "E",
    ["Pending Category", "Pending Category - DOWN Only"],
    1,
    chartLastRow,
    true
  );
  const travelSummaryHeaderRow: number = findRowByAliases(
    chartSheet,
    "I",
    ["Period", "Periode"],
    1,
    chartLastRow
  );
  const slaSummaryHeaderRow: number = findRowByAliases(
    slaSheet,
    "D",
    ["SLA Dashboard Summary"],
    1,
    slaLastRow
  );
  const top10HeaderRow: number = findRowByAliases(
    top10Sheet,
    "A",
    ["Rank"],
    1,
    top10LastRow
  );
  const operationalConcernRow: number = findRowByAliases(
    top10Sheet,
    "A",
    ["Operational Concern"],
    1,
    top10LastRow
  );
  const improvementRow: number = findRowByAliases(
    top10Sheet,
    "A",
    ["Improvement"],
    1,
    top10LastRow
  );

  const dashboardTitle: string = readText(chartSheet, "A1").toUpperCase();
  const reportType: string = dashboardTitle.indexOf("MONTHLY") >= 0
    ? "MONTHLY"
    : "WEEKLY";

  const payload: ReportPptPayloadV2 = {
    schema_version: "2.0",
    report_type: reportType,
    period_label: safeText(periodLabel),
    period_short: safeText(periodShort),
    week_label: safeText(weekLabel),
    output_file_name: safeText(outputFileName),

    kpi: {
      total_ticket: readNumberBesideLabel(chartSheet, "A", "B", ["Total Closed Ticket"]),
      ticket_down: readNumberBesideLabel(chartSheet, "A", "B", ["Ticket DOWN"]),
      ticket_others: readNumberBesideLabel(chartSheet, "A", "B", ["Ticket Others"]),
      mttr_gross: readNumberBesideLabel(chartSheet, "A", "B", ["Average MTTR Gross (Hour)"]),
      average_pending: readNumberBesideLabel(chartSheet, "A", "B", ["Average Pending (Hour)"]),
      mttr_all: readNumberBesideLabel(chartSheet, "A", "B", ["Average MTTR Bersih - All (Hour)"]),
      mttr_down: readNumberBesideLabel(chartSheet, "A", "B", ["Average MTTR Bersih - DOWN (Hour)"]),
      travel_time: readNumberBesideLabel(chartSheet, "A", "B", ["Average Travel Time (Hour)"])
    },

    sla: {
      average_mttr: readNumberBesideLabel(slaSheet, "D", "E", ["Average MTTR Bersih (Hour)"]),
      resolution_achievement: readNumberBesideLabel(slaSheet, "D", "E", ["Resolution SLA Achievement"]),
      regular_update_achievement: readNumberBesideLabel(slaSheet, "D", "E", ["Regular Update Achievement"]),
      total_achievement: readNumberBesideLabel(slaSheet, "D", "E", ["Total SLA Achievement"]),
      ticket_comply: readTextBesideLabel(slaSheet, "D", "E", ["Ticket Comply / Total"])
    },

    narrative: {
      operational_concern: readFirstNonEmptyBelow(
        top10Sheet,
        "A",
        operationalConcernRow,
        3
      ),
      improvement: readFirstNonEmptyBelow(
        top10Sheet,
        "A",
        improvementRow,
        3
      )
    },

    // Ukuran mengikuti rasio slot pada template PPT 4-slide.
    charts: {
      ticket_category: getChartImage(
        chartSheet,
        "chWeeklyCategoryFE",
        700,
        700,
        175,
        175
      ),
      travel_category: getChartImage(
        chartSheet,
        "chWeeklyTravelStatus",
        700,
        700,
        175,
        175
      ),
      trend_all: getChartImage(
        chartSheet,
        "chWeeklyTrendAll",
        900,
        440,
        307,
        150
      ),
      trend_down: getChartImage(
        chartSheet,
        "chWeeklyTrendDown",
        900,
        440,
        324,
        158
      ),
      long_contributor: getChartImage(
        chartSheet,
        "chWeeklyLongContributor",
        920,
        600,
        333,
        217
      ),
      average_contributor: getChartImage(
        chartSheet,
        "chWeeklyEachContributor",
        1070,
        645,
        387,
        233
      )
    },

    // Tabel dikirim sebagai teks agar Python membuat native PowerPoint table.
    table_data: {
      all_ticket: extractTableAt(
        chartSheet,
        "A",
        "E",
        allPerformanceHeaderRow,
        chartLastRow,
        7
      ),
      down_ticket: extractTableAt(
        chartSheet,
        "G",
        "K",
        downPerformanceHeaderRow,
        chartLastRow,
        7
      ),
      long_contributor: extractTableAt(
        chartSheet,
        "A",
        "C",
        longContributorHeaderRow,
        chartLastRow,
        15
      ),
      pending_category: extractTableAt(
        chartSheet,
        "E",
        "G",
        pendingCategoryHeaderRow,
        chartLastRow,
        15
      ),
      travel_summary: extractTableAt(
        chartSheet,
        "I",
        "K",
        travelSummaryHeaderRow,
        Math.min(chartLastRow, travelSummaryHeaderRow + 2),
        2
      ),
      sla_summary: extractTableAt(
        slaSheet,
        "D",
        "E",
        slaSummaryHeaderRow,
        Math.min(slaLastRow, slaSummaryHeaderRow + 5),
        5
      ),
      top10: extractTableAt(
        top10Sheet,
        "A",
        "F",
        top10HeaderRow,
        Math.min(top10LastRow, top10HeaderRow + 10),
        10
      )
    }
  };

  return JSON.stringify(payload);
}

function resolveTop10Sheet(
  workbook: ExcelScript.Workbook
): ExcelScript.Worksheet {
  const candidateNames: string[] = [
    "Sheet2",
    "Top 10 Ticket Longest MTTR"
  ];

  for (let index: number = 0; index < candidateNames.length; index++) {
    const worksheet: ExcelScript.Worksheet | undefined = workbook.getWorksheet(
      candidateNames[index]
    );
    if (!worksheet) {
      continue;
    }

    try {
      findRowByAliases(
        worksheet,
        "A",
        ["Rank"],
        1,
        getLastUsedRow(worksheet)
      );
      return worksheet;
    } catch (error) {
      // Coba sheet kompatibilitas berikutnya.
    }
  }

  throw new Error(
    "Sheet Top 10 tidak ditemukan. Gunakan 'Sheet2' atau 'Top 10 Ticket Longest MTTR'."
  );
}

function requireWorksheet(
  workbook: ExcelScript.Workbook,
  sheetName: string
): ExcelScript.Worksheet {
  const worksheet: ExcelScript.Worksheet | undefined = workbook.getWorksheet(sheetName);
  if (!worksheet) {
    throw new Error(`Worksheet '${sheetName}' tidak ditemukan.`);
  }
  return worksheet;
}

function getChartImage(
  worksheet: ExcelScript.Worksheet,
  chartName: string,
  width: number,
  height: number,
  layoutWidthPoints: number,
  layoutHeightPoints: number
): string {
  // Jangan chain getCharts().find(). Pada sebagian runtime Office Scripts,
  // chain tersebut ditranspilasi menjadi findAsync yang tidak tersedia.
  const charts: ExcelScript.Chart[] = worksheet.getCharts();
  let chart: ExcelScript.Chart | undefined = undefined;
  for (let index: number = 0; index < charts.length; index++) {
    const candidate: ExcelScript.Chart = charts[index];
    if (candidate.getName() === chartName) {
      chart = candidate;
      break;
    }
  }

  if (!chart) {
    throw new Error(
      `Chart '${chartName}' tidak ditemukan pada sheet '${worksheet.getName()}'.`
    );
  }

  const originalWidth: number = chart.getWidth();
  const originalHeight: number = chart.getHeight();
  try {
    // Mengubah rasio shape lebih dahulu memaksa Excel menata ulang title,
    // legend, axis, dan plot area sesuai ukuran fisik slot PowerPoint.
    // Hasil PNG tetap diekspor pada resolusi tinggi melalui width/height.
    chart.setWidth(layoutWidthPoints);
    chart.setHeight(layoutHeightPoints);

    return chart.getImage(
      width,
      height,
      ExcelScript.ImageFittingMode.fit
    );
  } finally {
    chart.setWidth(originalWidth);
    chart.setHeight(originalHeight);
  }
}

function extractTableAt(
  worksheet: ExcelScript.Worksheet,
  startColumn: string,
  endColumn: string,
  headerRow: number,
  maximumScanRow: number,
  maximumDataRows: number
): NativeTablePayload {
  const headerTexts: string[] = worksheet
    .getRange(`${startColumn}${headerRow}:${endColumn}${headerRow}`)
    .getTexts()[0];
  const headers: string[] = [];
  for (let columnIndex: number = 0; columnIndex < headerTexts.length; columnIndex++) {
    headers.push(displayText(headerTexts[columnIndex]));
  }

  const dataStartRow: number = headerRow + 1;
  const dataEndRow: number = findContiguousEndRow(
    worksheet,
    startColumn,
    dataStartRow,
    maximumScanRow
  );

  let sourceRows: string[][] = [];
  if (dataEndRow >= dataStartRow) {
    const rawRows: string[][] = worksheet
      .getRange(`${startColumn}${dataStartRow}:${endColumn}${dataEndRow}`)
      .getTexts();

    for (let rowIndex: number = 0; rowIndex < rawRows.length; rowIndex++) {
      const rawRow: string[] = rawRows[rowIndex];
      const normalizedRow: string[] = [];
      let hasValue: boolean = false;

      for (let columnIndex: number = 0; columnIndex < rawRow.length; columnIndex++) {
        const normalizedValue: string = displayText(rawRow[columnIndex]);
        normalizedRow.push(normalizedValue);
        if (normalizedValue !== "-") {
          hasValue = true;
        }
      }

      if (hasValue) {
        sourceRows.push(normalizedRow);
      }
    }
  }

  if (sourceRows.length <= maximumDataRows) {
    return { headers, rows: sourceRows };
  }

  const visibleRows: string[][] = sourceRows.slice(0, maximumDataRows - 1);
  const hiddenCount: number = sourceRows.length - visibleRows.length;
  const notice: string[] = new Array(headers.length).fill("-");
  notice[0] = `+${hiddenCount} periode lainnya (lihat Excel)`;
  visibleRows.push(notice);

  return { headers, rows: visibleRows };
}

function findContiguousEndRow(
  worksheet: ExcelScript.Worksheet,
  columnLetter: string,
  startRow: number,
  maximumRow: number
): number {
  if (maximumRow < startRow) {
    return startRow - 1;
  }

  const texts: string[][] = worksheet
    .getRange(`${columnLetter}${startRow}:${columnLetter}${maximumRow}`)
    .getTexts();

  let endRow: number = startRow - 1;
  for (let index: number = 0; index < texts.length; index++) {
    const currentText: string = (texts[index][0] ?? "").trim();
    if (currentText === "") {
      break;
    }
    endRow = startRow + index;
  }
  return endRow;
}

function getLastUsedRow(
  worksheet: ExcelScript.Worksheet
): number {
  const usedRange: ExcelScript.Range = worksheet.getUsedRange(true);
  return usedRange.getRowIndex() + usedRange.getRowCount();
}

function findRowByAliases(
  worksheet: ExcelScript.Worksheet,
  columnLetter: string,
  aliases: string[],
  startRow: number,
  maximumRow: number,
  allowPrefixMatch: boolean = false
): number {
  if (maximumRow < startRow) {
    throw new Error(
      `Range pencarian ${worksheet.getName()}!${columnLetter}${startRow}:${columnLetter}${maximumRow} tidak valid.`
    );
  }

  const normalizedAliases: string[] = aliases.map((value: string) =>
    normalizeSearchText(value)
  );
  const texts: string[][] = worksheet
    .getRange(`${columnLetter}${startRow}:${columnLetter}${maximumRow}`)
    .getTexts();

  for (let index: number = 0; index < texts.length; index++) {
    const candidate: string = normalizeSearchText(texts[index][0] ?? "");
    const isMatch: boolean = normalizedAliases.some((alias: string) =>
      candidate === alias ||
      (allowPrefixMatch && candidate.indexOf(alias) === 0)
    );
    if (isMatch) {
      return startRow + index;
    }
  }

  throw new Error(
    `Header '${aliases.join(" / ")}' tidak ditemukan pada kolom ${columnLetter} sheet '${worksheet.getName()}'.`
  );
}

function normalizeSearchText(value: string): string {
  return (value ?? "")
    .replace(/\s+/g, " ")
    .trim()
    .toUpperCase();
}

function readNumberBesideLabel(
  worksheet: ExcelScript.Worksheet,
  labelColumn: string,
  valueColumn: string,
  aliases: string[]
): number {
  const row: number = findRowByAliases(
    worksheet,
    labelColumn,
    aliases,
    1,
    getLastUsedRow(worksheet)
  );
  return readNumber(worksheet, `${valueColumn}${row}`);
}

function readTextBesideLabel(
  worksheet: ExcelScript.Worksheet,
  labelColumn: string,
  valueColumn: string,
  aliases: string[]
): string {
  const row: number = findRowByAliases(
    worksheet,
    labelColumn,
    aliases,
    1,
    getLastUsedRow(worksheet)
  );
  return readText(worksheet, `${valueColumn}${row}`);
}

function readFirstNonEmptyBelow(
  worksheet: ExcelScript.Worksheet,
  columnLetter: string,
  labelRow: number,
  maximumDistance: number
): string {
  const lastRow: number = Math.min(
    getLastUsedRow(worksheet),
    labelRow + maximumDistance
  );

  for (let row: number = labelRow + 1; row <= lastRow; row++) {
    const value: string = worksheet.getRange(`${columnLetter}${row}`).getText().trim();
    if (value !== "") {
      return value;
    }
  }

  return "-";
}

function readNumber(
  worksheet: ExcelScript.Worksheet,
  address: string
): number {
  const value: string | number | boolean = worksheet.getRange(address).getValue();
  if (typeof value === "number") {
    return isFinite(value) ? value : 0;
  }
  if (typeof value === "string") {
    const parsed: number = Number(value.trim().replace(",", "."));
    return isFinite(parsed) ? parsed : 0;
  }
  return 0;
}

function readText(
  worksheet: ExcelScript.Worksheet,
  address: string
): string {
  return displayText(worksheet.getRange(address).getText());
}

function displayText(value: string): string {
  const normalized: string = (value ?? "").trim();
  return normalized === "" ? "-" : normalized;
}

function safeText(value: string): string {
  return displayText(value);
}
