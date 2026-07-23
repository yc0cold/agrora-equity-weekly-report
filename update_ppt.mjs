import path from "node:path";
import { fileURLToPath } from "node:url";
import { FileBlob, PresentationFile, SpreadsheetFile } from "@oai/artifact-tool";

const projectDir = path.dirname(fileURLToPath(import.meta.url));
const templatePath = path.join(projectDir, "template", "equity_weekly_template_yc.pptx");
const excelPath = path.join(projectDir, "output", "market_data.xlsx");
const outputPath = path.join(projectDir, "output", "equity_weekly_updated.pptx");

function records(ndjson) {
  return ndjson.split(/\r?\n/).filter(Boolean).map((line) => JSON.parse(line));
}

function formatPercentPoint(value) {
  const number = Number(value);
  if (!Number.isFinite(number)) return "-";
  return `${number.toFixed(2)}%`;
}

function excelTable(recordsList, sheetName) {
  return recordsList.find(
    (record) => record.kind === "table" && record.sheet === sheetName,
  );
}

function dateText(value) {
  return String(value).slice(0, 10);
}

function monthlySample(rows) {
  const byMonth = new Map();
  [...rows]
    .sort((a, b) => new Date(a[0]) - new Date(b[0]))
    .forEach((row) => {
    const date = new Date(row[0]);
    const monthKey = `${date.getFullYear()}-${date.getMonth()}`;
    byMonth.set(monthKey, row);
    });
  return [...byMonth.values()].sort((a, b) => new Date(a[0]) - new Date(b[0]));
}

function monthLabels(rows) {
  return rows.map((row) => {
    const date = new Date(row[0]);
    return `${date.toLocaleString("en-US", { month: "short" })} ${String(date.getFullYear()).slice(-2)}`;
  });
}

function quarterAxisLabels(rows) {
  return rows.map((row, index) => {
    if (index % 3 === 0 || index === rows.length - 1) {
      const date = new Date(row[0]);
      return `${date.toLocaleString("en-US", { month: "short" })} ${String(date.getFullYear()).slice(-2)}`;
    }
    // Unique zero-width labels preserve every monthly point without crowding the axis.
    return "\u200B".repeat(index + 1);
  });
}

function rollingAverage(rows, valueIndex, windowSize = 5) {
  return rows.map((row, index) => {
    const start = Math.max(0, index - windowSize + 1);
    const values = rows
      .slice(start, index + 1)
      .map((item) => Number(item[valueIndex]))
      .filter(Number.isFinite);
    return [row[0], values.reduce((sum, value) => sum + value, 0) / values.length];
  });
}

function lastTwelveMonths(rows) {
  const dated = rows
    .filter((row) => row[0] && Number.isFinite(Number(row[1])))
    .sort((a, b) => new Date(a[0]) - new Date(b[0]));
  const latest = new Date(dated.at(-1)[0]);
  const cutoff = new Date(latest);
  cutoff.setFullYear(cutoff.getFullYear() - 1);
  return dated.filter((row) => new Date(row[0]) >= cutoff);
}

function weeklySample(rows) {
  return rows.filter((_, index) => index % 5 === 0 || index === rows.length - 1);
}

function sentimentRisk(label) {
  const normalized = String(label).toUpperCase();
  if (normalized.includes("GREED")) return 1;
  if (normalized.includes("FEAR")) return -1;
  return 0;
}

function sentimentColor(label) {
  const normalized = String(label).toUpperCase();
  if (normalized === "EXTREME FEAR") return "#C0392B";
  if (normalized === "FEAR") return "#D98C7F";
  if (normalized === "NEUTRAL") return "#A2A2A5";
  if (normalized === "GREED") return "#7399C6";
  if (normalized === "EXTREME GREED") return "#002C5F";
  return "#000000";
}

function putCallState(value) {
  if (value <= 0.75) return { label: "GREED", risk: 1 };
  if (value >= 0.95) return { label: "FEAR", risk: -1 };
  return { label: "NEUTRAL", risk: 0 };
}

function gaugePositionPercent(label, score) {
  const normalized = String(label).toUpperCase();
  const bands = normalized === "EXTREME FEAR"
    ? [0, 24, 0, 20]
    : normalized === "FEAR"
      ? [25, 44, 20, 40]
      : normalized === "NEUTRAL"
        ? [45, 55, 40, 60]
        : normalized === "GREED"
          ? [56, 75, 60, 80]
          : [76, 100, 80, 100];
  const [dataMin, dataMax, visualMin, visualMax] = bands;
  const clamped = Math.max(dataMin, Math.min(dataMax, Number(score)));
  return visualMin + ((clamped - dataMin) / Math.max(1, dataMax - dataMin)) * (visualMax - visualMin);
}

function addLatestValueLabel(slide, name, value, color, chartBox, min, max, offsetY = 0) {
  const ratio = (Number(value) - min) / Math.max(0.0001, max - min);
  const top = chartBox.top + 5 + (1 - Math.max(0, Math.min(1, ratio))) * (chartBox.height - 18) + offsetY;
  const label = slide.shapes.add({
    geometry: "textbox",
    name,
    position: { left: chartBox.left + chartBox.width - 35, top, width: 34, height: 12 },
    fill: "#FFFFFF",
    line: { fill: "none", width: 0 },
  });
  label.text = String(value);
  label.text.style = {
    fontSize: 8,
    typeface: "Calibri",
    bold: true,
    color,
    alignment: "right",
  };
}

async function replaceTableTokens(deck, tokenValues) {
  let replacements = 0;
  for (const slide of deck.slides.items) {
    const layoutBlob = await slide.export({ format: "layout" });
    const layout = JSON.parse(await layoutBlob.text());
    for (const element of layout.elements ?? []) {
      if (element.kind === "shape" && Object.hasOwn(tokenValues, element.text?.trim())) {
        deck.resolve(element.aid).text.replace(element.text, tokenValues[element.text.trim()]);
        replacements += 1;
      }
      if (element.kind !== "table" || !Array.isArray(element.cells)) continue;
      const table = deck.resolve(element.aid);
      for (const cellInfo of element.cells) {
        const token = typeof cellInfo.text === "string" ? cellInfo.text.trim() : "";
        if (!Object.hasOwn(tokenValues, token)) continue;
        table.getCell(cellInfo.row - 1, cellInfo.column - 1).value = tokenValues[token];
        replacements += 1;
      }
    }
  }
  return replacements;
}

function formatReturn(value) {
  if (value === null || value === undefined || Number.isNaN(Number(value))) return "-";
  const number = Number(value);
  return number < 0 ? `(${Math.abs(number).toFixed(2)})` : number.toFixed(2);
}

function formatValue(value, columnIndex) {
  if (value === null || value === undefined || value === "") return "-";
  const number = Number(value);
  if (!Number.isFinite(number)) return String(value);
  if (columnIndex === 1) return String(Math.round(number));
  if (columnIndex >= 2 && columnIndex <= 5) return formatReturn(number);
  if (columnIndex >= 6 && columnIndex <= 8) return number.toFixed(2);
  if (columnIndex === 9) return Number.isInteger(number) ? String(number) : number.toFixed(2);
  return String(value);
}

async function main() {
  const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(excelPath));
  const workbookSnapshot = await workbook.inspect({
    kind: "table",
    range: "Market Performance!A1:K9",
    tableMaxRows: 12,
    tableMaxCols: 12,
    maxChars: 20000,
  });
  const marketTable = records(workbookSnapshot.ndjson).find(
    (record) => record.kind === "table" && record.sheet === "Market Performance",
  );
  if (!marketTable || !Array.isArray(marketTable.values)) {
    throw new Error("Market Performance!A1:K9 데이터를 찾지 못했습니다.");
  }

  const [headers, ...dataRows] = marketTable.values;
  const expectedHeaders = ["As of", "Equities", "Level", "1 week", "QTD", "YTD", "1 year", "NTM P/E", "P/B", "Div. Yld.", "Mkt. Cap (bn)"];
  if (JSON.stringify(headers) !== JSON.stringify(expectedHeaders) || dataRows.length !== 8) {
    throw new Error("Market Performance 시트의 열 또는 행 구조가 예상과 다릅니다.");
  }

  const breadthSnapshot = await workbook.inspect({
    kind: "table",
    range: "Market Breadth!A1:D2",
    tableMaxRows: 3,
    tableMaxCols: 5,
    maxChars: 10000,
  });
  const breadthTable = records(breadthSnapshot.ndjson).find(
    (record) => record.kind === "table" && record.sheet === "Market Breadth",
  );
  if (!breadthTable || !Array.isArray(breadthTable.values) || breadthTable.values.length < 2) {
    throw new Error("Market Breadth!A1:D2 데이터를 찾지 못했습니다.");
  }
  const breadthRow = breadthTable.values.at(-1);
  const tokenValues = {
    "{{breadth.above_20_dma}}": formatPercentPoint(breadthRow[1]),
    "{{breadth.above_50_dma}}": formatPercentPoint(breadthRow[2]),
    "{{breadth.above_200_dma}}": formatPercentPoint(breadthRow[3]),
  };

  const riskSnapshot = await workbook.inspect({
    kind: "table",
    range: "Risk Sentiment!A1:C20",
    tableMaxRows: 20,
    tableMaxCols: 5,
    maxChars: 20000,
  });
  const riskTable = excelTable(records(riskSnapshot.ndjson), "Risk Sentiment");
  if (!riskTable || riskTable.values.length < 6) {
    throw new Error("Risk Sentiment 시트 데이터를 찾지 못했습니다.");
  }
  const riskRows = riskTable.values.slice(1);

  const putCallSnapshot = await workbook.inspect({
    kind: "table",
    range: "Put Call History!A1:B1000",
    tableMaxRows: 1000,
    tableMaxCols: 3,
    maxChars: 150000,
  });
  const putCallTable = excelTable(records(putCallSnapshot.ndjson), "Put Call History");
  const putCallRows = lastTwelveMonths(putCallTable.values.slice(1));
  const putCallSeries = weeklySample(rollingAverage(putCallRows, 1));

  const vixSnapshot = await workbook.inspect({
    kind: "table",
    range: "VIX History!A1:C1000",
    tableMaxRows: 1000,
    tableMaxCols: 4,
    maxChars: 180000,
  });
  const vixTable = excelTable(records(vixSnapshot.ndjson), "VIX History");
  const vixRows = weeklySample(lastTwelveMonths(vixTable.values.slice(1)));

  const deck = await PresentationFile.importPptx(await FileBlob.load(templatePath));
  const deckSnapshot = await deck.inspect({
    kind: "table,textbox",
    search: "Market Performance|Index Returns|Source: JP Morgan",
    maxChars: 20000,
  });
  const deckRecords = records(deckSnapshot.ndjson);
  const tableRecord = deckRecords.find((record) => record.kind === "table" && record.slide === 2);
  const sourceRecord = deckRecords.find((record) => record.kind === "textbox" && record.slide === 2 && String(record.text).startsWith("Source:"));
  if (!tableRecord || !sourceRecord) {
    throw new Error("PPT 2번 슬라이드의 표 또는 출처 상자를 찾지 못했습니다.");
  }

  const table = deck.resolve(tableRecord.id);
  for (let rowIndex = 0; rowIndex < dataRows.length; rowIndex += 1) {
    const excelRow = dataRows[rowIndex];
    const pptValues = excelRow.slice(1);
    for (let columnIndex = 0; columnIndex < pptValues.length; columnIndex += 1) {
      const cell = table.getCell(rowIndex + 2, columnIndex);
      cell.value = columnIndex === 0 ? String(pptValues[columnIndex]) : formatValue(pptValues[columnIndex], columnIndex);
      const isNegativeReturn = columnIndex >= 2 && columnIndex <= 5
        && Number(pptValues[columnIndex]) < 0;
      cell.text.style = {
        fontSize: 10.67,
        typeface: "Calibri",
        bold: columnIndex === 0,
        color: columnIndex === 0 ? "#002C5F" : isNegativeReturn ? "#C00000" : "#000000",
        alignment: columnIndex === 0 ? "left" : "right",
      };
    }
  }

  const source = deck.resolve(sourceRecord.id);
  source.text.replace(sourceRecord.text, "Source: J.P. Morgan Asset Management, Yahoo Finance");

  const riskSlide = deck.slides.items[7];
  const riskLayoutBlob = await riskSlide.export({ format: "layout" });
  const riskLayout = JSON.parse(await riskLayoutBlob.text());

  const triangleRecord = riskLayout.elements.find(
    (element) => element.kind === "shape" && element.geometry === "triangle" && element.bbox?.[1] < 135,
  );
  if (!triangleRecord) {
    throw new Error("8페이지 Risk Sentiment 객체 일부를 찾지 못했습니다.");
  }

  const currentRisk = riskRows.find((row) => row[0] === "Current");
  const comparisonRows = riskRows.filter((row) => row[0] !== "Current");
  const currentScore = Number(currentRisk[2]);
  const currentLabel = String(currentRisk[1]).toUpperCase();
  const triangle = deck.resolve(triangleRecord.aid);
  const gaugePercent = gaugePositionPercent(currentLabel, currentScore);
  triangle.position.left = 36 + gaugePercent / 100 * 432 - 3.64;

  const latestPutCall = Number(putCallSeries.at(-1)[1]);
  const putState = putCallState(latestPutCall);

  const latestVix = Number(vixRows.at(-1)[1]);
  const latestVix50 = Number(vixRows.at(-1)[2]);
  const vixRatio = latestVix / latestVix50;
  const vixLabel = vixRatio >= 1.10 ? "FEAR" : vixRatio <= 0.90 ? "GREED" : "NEUTRAL";
  const vixRisk = vixLabel === "GREED" ? 1 : vixLabel === "FEAR" ? -1 : 0;

  const overallScore = sentimentRisk(currentLabel) + putState.risk + vixRisk;
  const overallLabel = overallScore >= 2 ? "RISK ON" : overallScore <= -2 ? "RISK OFF" : "NEUTRAL";

  const periodKeys = ["previous_close", "one_week", "one_month", "one_year"];
  Object.assign(tokenValues, {
    "{{sentiment.current_summary}}": `${Math.round(currentScore)} · ${currentLabel}`,
    "{{sentiment.put_call_state}}": putState.label,
    "{{sentiment.vix_state}}": vixLabel,
    "{{sentiment.overall_risk}}": overallLabel,
  });
  comparisonRows.slice(0, 4).forEach((row, index) => {
    tokenValues[`{{sentiment.${periodKeys[index]}.period}}`] = String(row[0]);
    tokenValues[`{{sentiment.${periodKeys[index]}.label}}`] = String(row[1]);
    tokenValues[`{{sentiment.${periodKeys[index]}.score}}`] = String(Math.round(Number(row[2])));
  });

  let replacementCount = await replaceTableTokens(deck, tokenValues);
  if (replacementCount === Object.keys(tokenValues).length - 1) {
    const refreshedRiskLayout = JSON.parse(
      await (await riskSlide.export({ format: "layout" })).text(),
    );
    const overallRiskShape = refreshedRiskLayout.elements.find(
      (element) =>
        element.kind === "shape"
        && ["RISK ON", "RISK OFF", "NEUTRAL"].includes(String(element.text).trim().toUpperCase()),
    );
    if (overallRiskShape) {
      deck.resolve(overallRiskShape.aid).text.replace(
        overallRiskShape.text,
        tokenValues["{{sentiment.overall_risk}}"],
      );
      replacementCount += 1;
    }
  }
  if (replacementCount !== Object.keys(tokenValues).length) {
    throw new Error(`PPT 토큰 치환 수가 예상과 다릅니다: ${replacementCount}/${Object.keys(tokenValues).length}`);
  }

  const styledRiskLayout = JSON.parse(await (await riskSlide.export({ format: "layout" })).text());
  const currentSummaryShape = styledRiskLayout.elements.find(
    (element) => element.kind === "shape" && element.text === tokenValues["{{sentiment.current_summary}}"],
  );
  if (currentSummaryShape) {
    deck.resolve(currentSummaryShape.aid).text.style = {
      fontSize: 8,
      typeface: "Calibri",
      bold: true,
      color: sentimentColor(currentLabel),
      alignment: "center",
    };
  }
  const styledRiskTable = styledRiskLayout.elements.find(
    (element) => element.kind === "table" && element.text?.includes("Period | Sentiment | Score"),
  );
  if (styledRiskTable) {
    const table = deck.resolve(styledRiskTable.aid);
    comparisonRows.slice(0, 4).forEach((row, index) => {
      const color = sentimentColor(row[1]);
      table.getCell(index + 1, 1).text.style = {
        fontSize: 8,
        typeface: "Calibri",
        bold: true,
        color,
        alignment: "left",
      };
      table.getCell(index + 1, 2).text.style = {
        fontSize: 8,
        typeface: "Calibri",
        bold: true,
        color,
        alignment: "right",
      };
    });
  }

  const moveTextShape = (text, position) => {
    const element = styledRiskLayout.elements.find(
      (item) => item.kind === "shape" && item.text === text,
    );
    if (element) deck.resolve(element.aid).position = position;
  };
  moveTextShape("PUT AND CALL OPTIONS", { left: 489.6, top: 95.13, width: 293.76, height: 14 });
  moveTextShape("5-day average put/call ratio", { left: 489.6, top: 113, width: 432, height: 10 });
  moveTextShape("VIX AND ITS 50-DAY MOVING AVERAGE", { left: 489.6, top: 200, width: 293.76, height: 14 });
  moveTextShape("VIX · 50-day moving average", { left: 489.6, top: 218, width: 432, height: 10 });

  const chartRecords = records((await deck.inspect({ kind: "chart", maxChars: 20000 })).ndjson)
    .filter((record) => record.slide === 8)
    .sort((a, b) => a.bbox[1] - b.bbox[1]);
  if (chartRecords.length !== 2) {
    console.warn(
      "Warning: Risk Sentiment의 그래프 2개가 편집 가능한 PowerPoint 차트가 아닙니다. "
      + "기본 그림은 유지하며, 다음 단계에서 Excel 연결 차트로 교체합니다.",
    );
  } else {

  const putChart = deck.resolve(chartRecords[0].id);
  putChart.position = { left: 489.6, top: 126, width: 432, height: 71 };
  const putSeries = putChart.series.getItemAt(0);
  const putChartRows = monthlySample(putCallSeries);
  putSeries.name = "5-day average put/call ratio";
  putSeries.categories = quarterAxisLabels(putChartRows);
  putSeries.values = putChartRows.map((row) => Number(row[1]));
  putSeries.line = { style: "solid", fill: "#006FAE", width: 1 };
  const putLastLabel = putSeries.dataLabelOverrides.add(putChartRows.length - 1);
  putLastLabel.text = Number(putChartRows.at(-1)[1]).toFixed(2);
  putLastLabel.position = "outEnd";
  putLastLabel.textStyle.fontSize = 8;
  putLastLabel.textStyle.bold = true;
  putLastLabel.textStyle.fill = "#006FAE";
  const putValues = putCallSeries.map((row) => Number(row[1]));
  const putMin = Math.max(0, Math.floor((Math.min(...putValues) - 0.05) * 10) / 10);
  const putMax = Math.ceil((Math.max(...putValues) + 0.05) * 10) / 10;
  putChart.yAxis = {
    visible: true,
    position: "right",
    tickLabelPosition: "none",
    min: putMin,
    max: putMax,
    majorGridlines: { style: "solid", fill: "#E6ECF4", width: 0.5 },
  };
  addLatestValueLabel(
    riskSlide,
    "latest_put_call_value",
    Number(putChartRows.at(-1)[1]).toFixed(2),
    "#006FAE",
    { left: 489.6, top: 126, width: 432, height: 71 },
    putMin,
    putMax,
  );
  putChart.xAxis = {
    visible: true,
    position: "bottom",
    tickLabelPosition: "nextTo",
    textStyle: { fontSize: 6.5, fill: "#595959" },
    majorGridlines: null,
  };

  const vixChart = deck.resolve(chartRecords[1].id);
  vixChart.position = { left: 489.6, top: 231, width: 432, height: 68 };
  const vixSeries = vixChart.series.getItemAt(0);
  const vixChartRows = monthlySample(vixRows);
  vixSeries.name = "VIX";
  vixSeries.categories = quarterAxisLabels(vixChartRows);
  vixSeries.values = vixChartRows.map((row) => Number(row[1]));
  vixSeries.line = { style: "solid", fill: "#006FAE", width: 1 };
  const vixLastLabel = vixSeries.dataLabelOverrides.add(vixChartRows.length - 1);
  vixLastLabel.text = Number(vixChartRows.at(-1)[1]).toFixed(1);
  vixLastLabel.position = "outEnd";
  vixLastLabel.textStyle.fontSize = 8;
  vixLastLabel.textStyle.bold = true;
  vixLastLabel.textStyle.fill = "#006FAE";
  const vix50Series = vixChart.series.getItemAt(1);
  vix50Series.name = "50-day moving average";
  vix50Series.categories = quarterAxisLabels(vixChartRows);
  vix50Series.values = vixChartRows.map((row) => Number(row[2]));
  vix50Series.line = { style: "solid", fill: "#F28E00", width: 0.9 };
  const vix50LastLabel = vix50Series.dataLabelOverrides.add(vixChartRows.length - 1);
  vix50LastLabel.text = Number(vixChartRows.at(-1)[2]).toFixed(1);
  vix50LastLabel.position = "outEnd";
  vix50LastLabel.textStyle.fontSize = 8;
  vix50LastLabel.textStyle.bold = true;
  vix50LastLabel.textStyle.fill = "#F28E00";
  const allVixValues = vixRows.flatMap((row) => [Number(row[1]), Number(row[2])]);
  const vixMin = Math.max(0, Math.floor((Math.min(...allVixValues) - 2) / 5) * 5);
  const vixMax = Math.ceil((Math.max(...allVixValues) + 2) / 5) * 5;
  vixChart.yAxis = {
    visible: true,
    position: "right",
    tickLabelPosition: "none",
    min: vixMin,
    max: vixMax,
    majorGridlines: { style: "solid", fill: "#E6ECF4", width: 0.5 },
  };
  addLatestValueLabel(
    riskSlide,
    "latest_vix_value",
    Number(vixChartRows.at(-1)[1]).toFixed(1),
    "#006FAE",
    { left: 489.6, top: 231, width: 432, height: 68 },
    vixMin,
    vixMax,
    -5,
  );
  addLatestValueLabel(
    riskSlide,
    "latest_vix_50dma_value",
    Number(vixChartRows.at(-1)[2]).toFixed(1),
    "#F28E00",
    { left: 489.6, top: 231, width: 432, height: 68 },
    vixMin,
    vixMax,
    5,
  );
  vixChart.xAxis = {
    visible: true,
    position: "bottom",
    tickLabelPosition: "nextTo",
    textStyle: { fontSize: 6.5, fill: "#595959" },
    majorGridlines: null,
  };
  }

  const output = await PresentationFile.exportPptx(deck);
  await output.save(outputPath);
  console.log(`Updated PowerPoint saved: ${outputPath}`);
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
