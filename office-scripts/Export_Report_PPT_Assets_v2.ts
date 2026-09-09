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
  const top10Sheet: ExcelScript.Worksheet = requireWorksheet(
    workbook,
    "Top 10 Ticket Longest MTTR"
  );

  workbook
    .getApplication()
    .calculate(ExcelScript.CalculationType.full);

  const allPerformanceEndRow: number = findContiguousEndRow(
    chartSheet,
    "A",
    17,
    46
  );
  const downPerformanceEndRow: number = findContiguousEndRow(
    chartSheet,
    "G",
    17,
    46
  );
  const longContributorEndRow: number = findContiguousEndRow(
    chartSheet,
    "A",
    48,
    100
  );
  const pendingCategoryEndRow: number = findContiguousEndRow(
    chartSheet,
    "E",
    48,
    100
  );
  const top10EndRow: number = findContiguousEndRow(
    top10Sheet,
    "A",
    5,
    14
  );

  const payload: ReportPptPayloadV2 = {
    schema_version: "2.0",
    report_type: "WEEKLY",
    period_label: safeText(periodLabel),
    period_short: safeText(periodShort),
    week_label: safeText(weekLabel),
    output_file_name: safeText(outputFileName),

    kpi: {
      total_ticket: readNumber(chartSheet, "B5"),
      ticket_down: readNumber(chartSheet, "B6"),
      ticket_others: readNumber(chartSheet, "B7"),
      mttr_gross: readNumber(chartSheet, "B8"),
      average_pending: readNumber(chartSheet, "B9"),
      mttr_all: readNumber(chartSheet, "B10"),
      mttr_down: readNumber(chartSheet, "B11"),
      travel_time: readNumber(chartSheet, "B12")
    },

    sla: {
      average_mttr: readNumber(slaSheet, "E12"),
      resolution_achievement: readNumber(slaSheet, "E13"),
      regular_update_achievement: readNumber(slaSheet, "E14"),
      total_achievement: readNumber(slaSheet, "E15"),
      ticket_comply: readText(slaSheet, "E16")
    },

    narrative: {
      operational_concern: readText(top10Sheet, "A18"),
      improvement: readText(top10Sheet, "A22")
    },

    // Ukuran mengikuti rasio slot pada template PPT 4-slide.
    charts: {
      ticket_category: getChartImage(
        chartSheet,
        "chWeeklyCategoryFE",
        580,
        795,
        139,
        191
      ),
      travel_category: getChartImage(
        chartSheet,
        "chWeeklyTravelStatus",
        580,
        710,
        134,
        165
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
      all_ticket: extractTable(
        chartSheet,
        "A16:E16",
        `A17:E${Math.max(17, allPerformanceEndRow)}`,
        7
      ),
      down_ticket: extractTable(
        chartSheet,
        "G16:K16",
        `G17:K${Math.max(17, downPerformanceEndRow)}`,
        7
      ),
      long_contributor: extractTable(
        chartSheet,
        "A47:C47",
        `A48:C${Math.max(48, longContributorEndRow)}`,
        10
      ),
      pending_category: extractTable(
        chartSheet,
        "E47:G47",
        `E48:G${Math.max(48, pendingCategoryEndRow)}`,
        10
      ),
      travel_summary: extractTable(
        chartSheet,
        "I47:K47",
        "I48:K49",
        2
      ),
      sla_summary: extractTable(
        slaSheet,
        "D11:E11",
        "D12:E16",
        5
      ),
      top10: extractTable(
        top10Sheet,
        "A4:F4",
        `A5:F${Math.max(5, top10EndRow)}`,
        10
      )
    }
  };

  return JSON.stringify(payload);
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
  const chart: ExcelScript.Chart | undefined = worksheet
    .getCharts()
    .find((item: ExcelScript.Chart) => item.getName() === chartName);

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

function extractTable(
  worksheet: ExcelScript.Worksheet,
  headerAddress: string,
  dataAddress: string,
  maximumDataRows: number
): NativeTablePayload {
  const headers: string[] = worksheet
    .getRange(headerAddress)
    .getTexts()[0]
    .map((value: string) => displayText(value));

  const sourceRows: string[][] = worksheet
    .getRange(dataAddress)
    .getTexts()
    .map((row: string[]) => row.map((value: string) => displayText(value)))
    .filter((row: string[]) => row.some((value: string) => value !== "-"));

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
  const texts: string[][] = worksheet
    .getRange(`${columnLetter}${startRow}:${columnLetter}${maximumRow}`)
    .getTexts();

  let endRow: number = startRow;
  for (let index: number = 0; index < texts.length; index++) {
    const currentText: string = (texts[index][0] ?? "").trim();
    if (currentText === "") {
      break;
    }
    endRow = startRow + index;
  }
  return endRow;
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
