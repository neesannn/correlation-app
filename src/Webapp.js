import React, { useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";

function mean(arr) {
  return arr.reduce((a, b) => a + b, 0) / arr.length;
}

function rank(arr) {
  const sorted = arr
    .map((v, i) => ({ v, i }))
    .sort((a, b) => a.v - b.v);

  const ranks = new Array(arr.length);
  let i = 0;
  while (i < sorted.length) {
    let j = i;
    while (j + 1 < sorted.length && sorted[j + 1].v === sorted[i].v) j++;
    const avgRank = (i + j + 2) / 2;
    for (let k = i; k <= j; k++) ranks[sorted[k].i] = avgRank;
    i = j + 1;
  }
  return ranks;
}

function pearson(x, y) {
  if (!x.length || !y.length || x.length !== y.length) return NaN;
  const mx = mean(x);
  const my = mean(y);
  let num = 0;
  let dx = 0;
  let dy = 0;
  for (let i = 0; i < x.length; i++) {
    const a = x[i] - mx;
    const b = y[i] - my;
    num += a * b;
    dx += a * a;
    dy += b * b;
  }
  if (dx === 0 || dy === 0) return NaN;
  return num / Math.sqrt(dx * dy);
}

function spearman(x, y) {
  return pearson(rank(x), rank(y));
}

function normCdf(x) {
  const t = 1 / (1 + 0.2316419 * Math.abs(x));
  const d = 0.3989423 * Math.exp((-x * x) / 2);
  let prob =
    d *
    t *
    (0.3193815 +
      t * (-0.3565638 + t * (1.781478 + t * (-1.821256 + t * 1.330274))));
  if (x > 0) prob = 1 - prob;
  return prob;
}

function pValueFromCorrelation(r, n) {
  if (!Number.isFinite(r) || n < 4) return NaN;
  if (Math.abs(r) >= 1) return 0;
  const t = r * Math.sqrt((n - 2) / (1 - r * r));
  return 2 * (1 - normCdf(Math.abs(t)));
}

function significanceStars(p) {
  if (!Number.isFinite(p)) return "";
  if (p < 0.001) return "***";
  if (p < 0.01) return "**";
  if (p < 0.05) return "*";
  return "";
}

function formatNumber(v) {
  if (!Number.isFinite(v)) return "NA";
  return v.toFixed(2);
}

function getPairwiseNumericData(rows, columns) {
  const numericCols = columns.filter((col) => {
    const vals = rows.map((r) => Number(r[col])).filter((v) => Number.isFinite(v));
    return vals.length > 1;
  });

  const pairwise = {};
  for (const a of numericCols) {
    pairwise[a] = {};
    for (const b of numericCols) {
      const x = [];
      const y = [];
      for (const row of rows) {
        const va = Number(row[a]);
        const vb = Number(row[b]);
        if (Number.isFinite(va) && Number.isFinite(vb)) {
          x.push(va);
          y.push(vb);
        }
      }
      pairwise[a][b] = { x, y, n: x.length };
    }
  }
  return { numericCols, pairwise };
}

function linearFit(x, y) {
  if (!x.length || x.length !== y.length) return null;
  const mx = mean(x);
  const my = mean(y);
  let num = 0;
  let den = 0;
  for (let i = 0; i < x.length; i++) {
    num += (x[i] - mx) * (y[i] - my);
    den += (x[i] - mx) ** 2;
  }
  if (den === 0) return null;
  const slope = num / den;
  const intercept = my - slope * mx;
  return { slope, intercept };
}

function kde(values, points = 80) {
  if (!values.length) return [];
  const avg = mean(values);
  const min = Math.min(...values);
  const max = Math.max(...values);
  const sd = Math.sqrt(mean(values.map((v) => (v - avg) ** 2))) || 1;
  const h = 1.06 * sd * Math.pow(values.length, -1 / 5) || 1;
  const span = max - min || 1;
  const start = min - span * 0.1;
  const end = max + span * 0.1;
  const out = [];

  for (let i = 0; i < points; i++) {
    const x = start + ((end - start) * i) / (points - 1);
    let sum = 0;
    for (const v of values) {
      const z = (x - v) / h;
      sum += Math.exp(-0.5 * z * z) / Math.sqrt(2 * Math.PI);
    }
    out.push({ x, y: sum / (values.length * h) });
  }
  return out;
}

function minMax(arr) {
  const min = Math.min(...arr);
  const max = Math.max(...arr);
  if (min === max) return { min: min - 1, max: max + 1 };
  return { min, max };
}

function colorForCorrelation(r) {
  if (!Number.isFinite(r)) return "rgb(245,245,245)";
  const a = Math.min(Math.abs(r), 1);
  if (r >= 0) {
    const r1 = 253;
    const g1 = Math.round(247 - a * 95);
    const b1 = Math.round(250 - a * 120);
    return `rgb(${r1},${g1},${b1})`;
  }
  const rr = Math.round(242 - a * 70);
  const gg = Math.round(248 - a * 20);
  const bb = Math.round(232 - a * 50);
  return `rgb(${rr},${gg},${bb})`;
}

function buildSvgString(svgEl) {
  const serializer = new XMLSerializer();
  let source = serializer.serializeToString(svgEl);
  if (!source.match(/^<svg[^>]+xmlns="http:\/\/www\.w3\.org\/2000\/svg"/)) {
    source = source.replace(/^<svg/, '<svg xmlns="http://www.w3.org/2000/svg"');
  }
  if (!source.match(/^<svg[^>]+xmlns:xlink="http:\/\/www\.w3.org\/1999\/xlink"/)) {
    source = source.replace(/^<svg/, '<svg xmlns:xlink="http://www.w3.org/1999/xlink"');
  }
  return `<?xml version="1.0" standalone="no"?>\r\n${source}`;
}

function downloadTextFile(filename, content, type) {
  const blob = new Blob([content], { type });
  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
}

function downloadCSV(filename, rows) {
  const csv = rows.map((r) => r.join(",")).join("\n");
  downloadTextFile(filename, csv, "text/csv;charset=utf-8;");
}

function CorrelationSvg({
  analysis,
  method = "pearson",
  size = 980,
  svgRef,
  legendOffset,
  onLegendMouseDown,
  plotTitle,
  fontSettings,
}) {
  if (!analysis || !analysis.columns.length) return null;

  const cols = analysis.columns;
  const n = cols.length;
  const cell = 108;
  const left = 86;
  const top = 42;
  const right = 190;
  const bottom = 64;
  const plotW = left + n * cell + right;
  const plotH = top + n * cell + bottom;
  const actualSize = size || Math.max(plotW, plotH);
  const scale = actualSize / Math.max(plotW, plotH);
  const width = plotW * scale;
  const height = plotH * scale;

  const metric = method === "pearson" ? analysis.pearson : analysis.spearman;
  const pmat = method === "pearson" ? analysis.pearsonP : analysis.spearmanP;

  const scatterStroke = "#d97e9f";
  const scatterFill = "rgba(240, 171, 194, 0.40)";
  const densityFill = "#dce8d6";

  const titleSize = fontSettings.title * scale;
  const varLabelSize = fontSettings.variable * scale;
  const corrSize = fontSettings.correlation * scale;
  const starSize = fontSettings.significance * scale;
  const legendTickSize = fontSettings.legend * scale;

  const renderScatter = (xValues, yValues, i, j) => {
    if (!xValues.length || !yValues.length) return null;
    const xRange = minMax(xValues);
    const yRange = minMax(yValues);
    const fit = linearFit(xValues, yValues);
    const x0 = left + j * cell;
    const y0 = top + i * cell;
    const pad = 10 * scale;

    const sx = (v) => x0 * scale + pad + ((v - xRange.min) / (xRange.max - xRange.min)) * (cell * scale - 2 * pad);
    const sy = (v) => y0 * scale + (cell * scale - pad) - ((v - yRange.min) / (yRange.max - yRange.min)) * (cell * scale - 2 * pad);

    const line = fit
      ? {
          x1: sx(xRange.min),
          y1: sy(fit.slope * xRange.min + fit.intercept),
          x2: sx(xRange.max),
          y2: sy(fit.slope * xRange.max + fit.intercept),
        }
      : null;

    return (
      <g key={`scatter-${i}-${j}`}>
        <rect x={x0 * scale} y={y0 * scale} width={cell * scale} height={cell * scale} fill="#ffffff" stroke="#c9c9c9" strokeWidth={1 * scale} />
        {[0.25, 0.5, 0.75].map((g, idx) => (
          <g key={idx}>
            <line x1={x0 * scale + g * cell * scale} y1={y0 * scale} x2={x0 * scale + g * cell * scale} y2={y0 * scale + cell * scale} stroke="#ebebeb" strokeWidth={0.7 * scale} />
            <line x1={x0 * scale} y1={y0 * scale + g * cell * scale} x2={x0 * scale + cell * scale} y2={y0 * scale + g * cell * scale} stroke="#ebebeb" strokeWidth={0.7 * scale} />
          </g>
        ))}
        {xValues.map((xv, idx) => (
          <circle key={idx} cx={sx(xv)} cy={sy(yValues[idx])} r={2.4 * scale} fill={scatterFill} stroke="none" />
        ))}
        {line && <line x1={line.x1} y1={line.y1} x2={line.x2} y2={line.y2} stroke={scatterStroke} strokeWidth={2 * scale} />}
      </g>
    );
  };

  const renderDensity = (values, i, j) => {
    if (!values.length) return null;
    const dens = kde(values, 90);
    if (!dens.length) return null;
    const xRange = minMax(dens.map((d) => d.x));
    const yRange = minMax(dens.map((d) => d.y));
    const x0 = left + j * cell;
    const y0 = top + i * cell;
    const pad = 8 * scale;

    const sx = (v) => x0 * scale + pad + ((v - xRange.min) / (xRange.max - xRange.min)) * (cell * scale - 2 * pad);
    const sy = (v) => y0 * scale + (cell * scale - pad) - ((v - yRange.min) / (yRange.max - yRange.min)) * (cell * scale - 2 * pad);

    const linePath = dens.map((d, idx) => `${idx === 0 ? "M" : "L"}${sx(d.x)},${sy(d.y)}`).join(" ");
    const fillPath = `${linePath} L ${sx(dens[dens.length - 1].x)},${y0 * scale + cell * scale - pad} L ${sx(dens[0].x)},${y0 * scale + cell * scale - pad} Z`;

    return (
      <g key={`density-${i}-${j}`}>
        <rect x={x0 * scale} y={y0 * scale} width={cell * scale} height={cell * scale} fill="#ffffff" stroke="#c9c9c9" strokeWidth={1 * scale} />
        {[0.25, 0.5, 0.75].map((g, idx) => (
          <g key={idx}>
            <line x1={x0 * scale + g * cell * scale} y1={y0 * scale} x2={x0 * scale + g * cell * scale} y2={y0 * scale + cell * scale} stroke="#ebebeb" strokeWidth={0.7 * scale} />
            <line x1={x0 * scale} y1={y0 * scale + g * cell * scale} x2={x0 * scale + cell * scale} y2={y0 * scale + g * cell * scale} stroke="#ebebeb" strokeWidth={0.7 * scale} />
          </g>
        ))}
        <path d={fillPath} fill={densityFill} opacity="0.95" />
        <path d={linePath} fill="none" stroke="#111111" strokeWidth={2.2 * scale} />
      </g>
    );
  };

  const renderUpper = (i, j) => {
    const r = metric[i][j];
    const p = pmat[i][j];
    const x0 = (left + j * cell) * scale;
    const y0 = (top + i * cell) * scale;
    const w = cell * scale;
    const h = cell * scale;
    return (
      <g key={`upper-${i}-${j}`}>
        <rect x={x0} y={y0} width={w} height={h} fill={colorForCorrelation(r)} stroke="#bdbdbd" strokeWidth={1 * scale} />
        <text x={x0 + w / 2} y={y0 + h * 0.50} textAnchor="middle" fontSize={corrSize} fontWeight="700" fill="#111111" dominantBaseline="middle">
          {formatNumber(r)}
        </text>
        <text x={x0 + w / 2} y={y0 + h * 0.72} textAnchor="middle" fontSize={starSize} fontWeight="700" fill="#111111" dominantBaseline="middle">
          {significanceStars(p)}
        </text>
      </g>
    );
  };

  const legendXOffset = legendOffset?.x ?? 60;
  const legendYOffset = legendOffset?.y ?? 0;
  const colorBarX = (left + n * cell + legendXOffset) * scale;
  const colorBarY = (top + 1.1 * cell + legendYOffset) * scale;
  const colorBarH = 4.1 * cell * scale;
  const colorBarW = 22 * scale;

  return (
    <svg ref={svgRef} width={width} height={height} viewBox={`0 0 ${width} ${height}`} style={{ background: "#ffffff", width: "100%", height: "auto" }}>
      <text x={width / 2} y={24 * scale} textAnchor="middle" fontSize={titleSize} fontWeight="700" fill="#222222">
        {plotTitle}
      </text>

      <defs>
        <linearGradient id={`grad-${method}`} x1="0" y1="1" x2="0" y2="0">
          <stop offset="0%" stopColor="rgb(183, 219, 167)" />
          <stop offset="50%" stopColor="rgb(245,245,245)" />
          <stop offset="100%" stopColor="rgb(247, 156, 183)" />
        </linearGradient>
      </defs>

      {cols.map((name, j) => (
        <g key={`col-${j}`}>
          <rect x={(left + j * cell) * scale} y={0} width={cell * scale} height={24 * scale} fill="#d9d9d9" stroke="#c2c2c2" strokeWidth={0.8 * scale} />
          <text x={(left + j * cell + cell / 2) * scale} y={12 * scale} textAnchor="middle" dominantBaseline="middle" fontSize={varLabelSize} fontWeight="600" fill="#333333">
            {name}
          </text>
        </g>
      ))}

      {cols.map((name, i) => (
        <g key={`row-${i}`}>
          <rect x={(left + n * cell + 2) * scale} y={(top + i * cell) * scale} width={28 * scale} height={cell * scale} fill="#d9d9d9" stroke="#c2c2c2" strokeWidth={0.8 * scale} />
          <text
            x={(left + n * cell + 16) * scale}
            y={(top + i * cell + cell / 2) * scale}
            textAnchor="middle"
            dominantBaseline="middle"
            fontSize={varLabelSize}
            fontWeight="600"
            fill="#333333"
            transform={`rotate(90 ${(left + n * cell + 16) * scale} ${(top + i * cell + cell / 2) * scale})`}
          >
            {name}
          </text>
        </g>
      ))}

      {cols.map((_, i) =>
        cols.map((__, j) => {
          const pair = analysis.pairwise[cols[j]][cols[i]];
          if (i === j) return renderDensity(pair.x, i, j);
          if (i > j) return renderScatter(pair.x, pair.y, i, j);
          return renderUpper(i, j);
        })
      )}

      <g onMouseDown={onLegendMouseDown} style={{ cursor: "move" }}>
        <rect x={colorBarX} y={colorBarY} width={colorBarW} height={colorBarH} fill={`url(#grad-${method})`} stroke="#bdbdbd" strokeWidth={0.8 * scale} />
        {[-1, -0.5, 0, 0.5, 1].map((v) => {
          const yy = colorBarY + colorBarH - ((v + 1) / 2) * colorBarH;
          return (
            <g key={v}>
              <line x1={colorBarX + colorBarW} y1={yy} x2={colorBarX + colorBarW + 6 * scale} y2={yy} stroke="#555555" strokeWidth={0.8 * scale} />
              <text x={colorBarX + colorBarW + 10 * scale} y={yy} textAnchor="start" dominantBaseline="middle" fontSize={legendTickSize} fill="#444444">
                {v.toFixed(1)}
              </text>
            </g>
          );
        })}
      </g>
    </svg>
  );
}

export default function Webapp() {
  const [fileName, setFileName] = useState("");
  const [rows, setRows] = useState([]);
  const [columns, setColumns] = useState([]);
  const [error, setError] = useState("");
  const [activeTab, setActiveTab] = useState("plot");
  const [corrMethod, setCorrMethod] = useState("pearson");
  const [plotSize, setPlotSize] = useState(980);
  const [exportDpi, setExportDpi] = useState(660);
  const [legendOffset, setLegendOffset] = useState({ x: 60, y: 0 });
  const [draggingLegend, setDraggingLegend] = useState(false);
  const [dragStart, setDragStart] = useState({ x: 0, y: 0, ox: 60, oy: 0 });
  const [plotTitle, setPlotTitle] = useState("Correlation Matrix");
  const [fontSettings, setFontSettings] = useState({
    title: 22,
    variable: 16,
    correlation: 22,
    significance: 16,
    legend: 12,
  });
  const svgRef = useRef(null);

  const analysis = useMemo(() => {
    if (!rows.length || !columns.length) return null;
    const { numericCols, pairwise } = getPairwiseNumericData(rows, columns);
    if (numericCols.length < 2) return null;

    const pearsonMatrix = [];
    const spearmanMatrix = [];
    const pearsonP = [];
    const spearmanP = [];
    const longTable = [];

    for (let i = 0; i < numericCols.length; i++) {
      const rowPearson = [];
      const rowSpearman = [];
      const rowPearsonP = [];
      const rowSpearmanP = [];
      for (let j = 0; j < numericCols.length; j++) {
        const a = numericCols[i];
        const b = numericCols[j];
        const { x, y, n } = pairwise[a][b];
        const r = pearson(x, y);
        const s = spearman(x, y);
        const p1 = pValueFromCorrelation(r, n);
        const p2 = pValueFromCorrelation(s, n);
        rowPearson.push(r);
        rowSpearman.push(s);
        rowPearsonP.push(p1);
        rowSpearmanP.push(p2);

        if (j > i) {
          longTable.push({
            var1: a,
            var2: b,
            n,
            pearson: r,
            pearsonP: p1,
            pearsonSig: significanceStars(p1),
            spearman: s,
            spearmanP: p2,
            spearmanSig: significanceStars(p2),
          });
        }
      }
      pearsonMatrix.push(rowPearson);
      spearmanMatrix.push(rowSpearman);
      pearsonP.push(rowPearsonP);
      spearmanP.push(rowSpearmanP);
    }

    return {
      columns: numericCols,
      pairwise,
      pearson: pearsonMatrix,
      spearman: spearmanMatrix,
      pearsonP,
      spearmanP,
      longTable,
    };
  }, [rows, columns]);

  async function handleFile(e) {
    const file = e.target.files[0];
    if (!file) return;
    setFileName(file.name);
    setError("");

    try {
      if (file.name.toLowerCase().endsWith(".csv")) {
        const text = await file.text();
        const workbook = XLSX.read(text, { type: "string" });
        const sheet = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheet];
        const json = XLSX.utils.sheet_to_json(worksheet, { defval: null });
        if (!json.length) throw new Error("empty");
        setRows(json);
        setColumns(Object.keys(json[0]));
      } else {
        const data = await file.arrayBuffer();
        const workbook = XLSX.read(data, { type: "array" });
        const sheet = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheet];
        const json = XLSX.utils.sheet_to_json(worksheet, { defval: null });
        if (!json.length) throw new Error("empty");
        setRows(json);
        setColumns(Object.keys(json[0]));
      }
    } catch {
      setError("文件读取失败。请确认第一行是列名，并上传 xlsx、xls 或 csv 文件。");
      setRows([]);
      setColumns([]);
    }
  }

  function exportMatrix(type) {
    if (!analysis) return;
    const matrix = type === "pearson" ? analysis.pearson : analysis.spearman;
    const header = ["Variable", ...analysis.columns];
    const body = analysis.columns.map((col, i) => [col, ...matrix[i].map((v) => (Number.isFinite(v) ? v : "NA"))]);
    downloadCSV(`${type}_matrix.csv`, [header, ...body]);
  }

  function exportLongTable() {
    if (!analysis) return;
    const header = ["Var1", "Var2", "N", "Pearson_r", "Pearson_p", "Pearson_sig", "Spearman_rho", "Spearman_p", "Spearman_sig"];
    const body = analysis.longTable.map((r) => [
      r.var1,
      r.var2,
      r.n,
      Number.isFinite(r.pearson) ? r.pearson : "NA",
      Number.isFinite(r.pearsonP) ? r.pearsonP : "NA",
      r.pearsonSig,
      Number.isFinite(r.spearman) ? r.spearman : "NA",
      Number.isFinite(r.spearmanP) ? r.spearmanP : "NA",
      r.spearmanSig,
    ]);
    downloadCSV("correlation_results_long_table.csv", [header, ...body]);
  }

  function downloadSvg() {
    if (!svgRef.current) return;
    const source = buildSvgString(svgRef.current);
    downloadTextFile(`correlation_${corrMethod}.svg`, source, "image/svg+xml;charset=utf-8");
  }

  function downloadPng() {
    if (!svgRef.current) return;
    const source = buildSvgString(svgRef.current);
    const blob = new Blob([source], { type: "image/svg+xml;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const img = new Image();
    img.onload = () => {
      const svg = svgRef.current;
      const bbox = svg.viewBox.baseVal;
      const widthIn = bbox.width / 96;
      const heightIn = bbox.height / 96;
      const canvas = document.createElement("canvas");
      canvas.width = Math.round(widthIn * exportDpi);
      canvas.height = Math.round(heightIn * exportDpi);
      const ctx = canvas.getContext("2d");
      ctx.fillStyle = "#ffffff";
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
      canvas.toBlob((pngBlob) => {
        const link = document.createElement("a");
        link.href = URL.createObjectURL(pngBlob);
        link.download = `correlation_${corrMethod}_${exportDpi}dpi.png`;
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
      }, "image/png");
      URL.revokeObjectURL(url);
    };
    img.src = url;
  }

  function handleLegendMouseDown(e) {
    setDraggingLegend(true);
    setDragStart({ x: e.clientX, y: e.clientY, ox: legendOffset.x, oy: legendOffset.y });
  }

  function handleMouseMove(e) {
    if (!draggingLegend) return;
    const svg = svgRef.current;
    if (!svg) return;
    const viewBox = svg.viewBox.baseVal;
    const renderedWidth = svg.getBoundingClientRect().width || viewBox.width;
    const scaleFactor = renderedWidth / viewBox.width;
    const dx = (e.clientX - dragStart.x) / scaleFactor;
    const dy = (e.clientY - dragStart.y) / scaleFactor;
    setLegendOffset({ x: dragStart.ox + dx, y: dragStart.oy + dy });
  }

  function handleMouseUp() {
    setDraggingLegend(false);
  }

  function updateFontSetting(key, value) {
    setFontSettings((prev) => ({ ...prev, [key]: Number(value) || prev[key] }));
  }

  function renderMatrix(matrix, pMatrix) {
    if (!analysis) return null;
    return (
      <div style={{ overflowX: "auto", marginTop: 20 }}>
        <table style={{ borderCollapse: "collapse", minWidth: 800, background: "#fff" }}>
          <thead>
            <tr>
              <th style={thStyle}>Variable</th>
              {analysis.columns.map((col) => <th key={col} style={thStyle}>{col}</th>)}
            </tr>
          </thead>
          <tbody>
            {analysis.columns.map((rowName, i) => (
              <tr key={rowName}>
                <td style={rowHeaderStyle}>{rowName}</td>
                {analysis.columns.map((colName, j) => (
                  <td key={colName} style={{ ...tdStyle, backgroundColor: colorForCorrelation(matrix[i][j]) }}>
                    <div style={{ fontWeight: "bold" }}>{formatNumber(matrix[i][j])}</div>
                    <div style={{ fontSize: 12 }}>{significanceStars(pMatrix[i][j])}</div>
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    );
  }

  return (
    <div style={pageStyle}>
      <div style={containerStyle}>
        <h1 style={{ marginBottom: 8 }}>Pearson / Spearman 相关性分析平台</h1>
        <p style={{ color: "#555", lineHeight: 1.8, marginTop: 0 }}>
          上传 xlsx、xls 或 csv 文件。系统会自动识别数值列，并生成上三角相关系数、下三角散点拟合线、对角线密度曲线的相关性图，支持高分辨率下载和用户自定义字体大小。
        </p>

        <div style={cardStyle}>
          <input type="file" accept=".xlsx,.xls,.csv" onChange={handleFile} />
          {fileName && <p style={{ marginTop: 10 }}>当前文件：{fileName}</p>}
          {error && <p style={{ marginTop: 10, color: "#b91c1c" }}>{error}</p>}
          {rows.length > 0 && <p style={{ marginTop: 10, color: "#166534" }}>成功读取 {rows.length} 行，{columns.length} 列</p>}
        </div>

        {analysis && (
          <div style={cardStyle}>
            <div style={toolbarWrapStyle}>
              <div style={toolbarGroupStyle}>
                <button style={buttonStyle} onClick={() => setActiveTab("plot")}>相关性图</button>
                <button style={buttonStyle} onClick={() => setActiveTab("pearson")}>Pearson矩阵</button>
                <button style={buttonStyle} onClick={() => setActiveTab("spearman")}>Spearman矩阵</button>
                <button style={buttonStyle} onClick={() => setActiveTab("table")}>逐对结果表</button>
              </div>
              <div style={toolbarGroupStyle}>
                <label style={labelStyle}>相关类型</label>
                <select value={corrMethod} onChange={(e) => setCorrMethod(e.target.value)} style={selectStyle}>
                  <option value="pearson">Pearson</option>
                  <option value="spearman">Spearman</option>
                </select>
                <label style={labelStyle}>图尺寸</label>
                <input type="number" min="800" max="2200" step="20" value={plotSize} onChange={(e) => setPlotSize(Number(e.target.value) || 980)} style={inputStyle} />
                <label style={labelStyle}>导出DPI</label>
                <input type="number" min="300" max="1200" step="10" value={exportDpi} onChange={(e) => setExportDpi(Number(e.target.value) || 660)} style={inputStyle} />
              </div>
            </div>

            <div style={{ marginTop: 16, display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))", gap: 12 }}>
              <div>
                <label style={labelBlockStyle}>图标题</label>
                <input type="text" value={plotTitle} onChange={(e) => setPlotTitle(e.target.value)} style={wideInputStyle} />
              </div>
              <div>
                <label style={labelBlockStyle}>标题字体</label>
                <input type="number" min="10" max="40" value={fontSettings.title} onChange={(e) => updateFontSetting("title", e.target.value)} style={wideInputStyle} />
              </div>
              <div>
                <label style={labelBlockStyle}>变量标签字体</label>
                <input type="number" min="8" max="30" value={fontSettings.variable} onChange={(e) => updateFontSetting("variable", e.target.value)} style={wideInputStyle} />
              </div>
              <div>
                <label style={labelBlockStyle}>相关系数字体</label>
                <input type="number" min="8" max="32" value={fontSettings.correlation} onChange={(e) => updateFontSetting("correlation", e.target.value)} style={wideInputStyle} />
              </div>
              <div>
                <label style={labelBlockStyle}>显著性星号字体</label>
                <input type="number" min="8" max="28" value={fontSettings.significance} onChange={(e) => updateFontSetting("significance", e.target.value)} style={wideInputStyle} />
              </div>
              <div>
                <label style={labelBlockStyle}>颜色标尺刻度字体</label>
                <input type="number" min="8" max="28" value={fontSettings.legend} onChange={(e) => updateFontSetting("legend", e.target.value)} style={wideInputStyle} />
              </div>
            </div>

            <div style={{ marginTop: 14 }}>
              <button style={buttonStyle} onClick={downloadSvg}>下载SVG图</button>
              <button style={buttonStyle} onClick={downloadPng}>下载PNG图</button>
              <button style={buttonStyle} onClick={() => setLegendOffset({ x: 60, y: 0 })}>重置颜色标尺位置</button>
              <button style={buttonStyle} onClick={() => exportMatrix("pearson")}>导出Pearson矩阵</button>
              <button style={buttonStyle} onClick={() => exportMatrix("spearman")}>导出Spearman矩阵</button>
              <button style={buttonStyle} onClick={exportLongTable}>导出逐对结果表</button>
            </div>

            {activeTab === "plot" && (
              <div style={{ marginTop: 24, background: "#fff", overflowX: "auto" }} onMouseMove={handleMouseMove} onMouseUp={handleMouseUp} onMouseLeave={handleMouseUp}>
                <div style={{ minWidth: Math.max(plotSize, 980), maxWidth: plotSize + 20 }}>
                  <CorrelationSvg
                    analysis={analysis}
                    method={corrMethod}
                    size={plotSize}
                    svgRef={svgRef}
                    legendOffset={legendOffset}
                    onLegendMouseDown={handleLegendMouseDown}
                    plotTitle={plotTitle}
                    fontSettings={fontSettings}
                  />
                </div>
              </div>
            )}

            {activeTab === "pearson" && renderMatrix(analysis.pearson, analysis.pearsonP)}
            {activeTab === "spearman" && renderMatrix(analysis.spearman, analysis.spearmanP)}

            {activeTab === "table" && (
              <div style={{ overflowX: "auto", marginTop: 20 }}>
                <table style={{ borderCollapse: "collapse", minWidth: 1100, background: "#fff" }}>
                  <thead>
                    <tr>
                      <th style={thStyle}>Var1</th>
                      <th style={thStyle}>Var2</th>
                      <th style={thStyle}>N</th>
                      <th style={thStyle}>Pearson r</th>
                      <th style={thStyle}>p</th>
                      <th style={thStyle}>Sig.</th>
                      <th style={thStyle}>Spearman ρ</th>
                      <th style={thStyle}>p</th>
                      <th style={thStyle}>Sig.</th>
                    </tr>
                  </thead>
                  <tbody>
                    {analysis.longTable.map((r, idx) => (
                      <tr key={idx}>
                        <td style={tdStyle}>{r.var1}</td>
                        <td style={tdStyle}>{r.var2}</td>
                        <td style={tdStyle}>{r.n}</td>
                        <td style={tdStyle}>{formatNumber(r.pearson)}</td>
                        <td style={tdStyle}>{Number.isFinite(r.pearsonP) ? r.pearsonP.toExponential(2) : "NA"}</td>
                        <td style={tdStyle}>{r.pearsonSig}</td>
                        <td style={tdStyle}>{formatNumber(r.spearman)}</td>
                        <td style={tdStyle}>{Number.isFinite(r.spearmanP) ? r.spearmanP.toExponential(2) : "NA"}</td>
                        <td style={tdStyle}>{r.spearmanSig}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
}

const pageStyle = {
  minHeight: "100vh",
  background: "#f5f7fb",
  padding: 30,
  fontFamily: "Arial, sans-serif",
};

const containerStyle = {
  maxWidth: 1420,
  margin: "0 auto",
};

const cardStyle = {
  background: "#ffffff",
  borderRadius: 12,
  padding: 20,
  marginTop: 20,
  boxShadow: "0 2px 8px rgba(0,0,0,0.08)",
};

const buttonStyle = {
  marginRight: 10,
  marginBottom: 10,
  padding: "10px 16px",
  border: "none",
  borderRadius: 8,
  background: "#2563eb",
  color: "#fff",
  cursor: "pointer",
};

const labelStyle = {
  marginRight: 8,
  fontSize: 14,
  color: "#333",
};

const labelBlockStyle = {
  display: "block",
  marginBottom: 6,
  fontSize: 14,
  color: "#333",
};

const selectStyle = {
  marginRight: 12,
  padding: "8px 10px",
  borderRadius: 8,
  border: "1px solid #cbd5e1",
};

const inputStyle = {
  width: 92,
  marginRight: 12,
  padding: "8px 10px",
  borderRadius: 8,
  border: "1px solid #cbd5e1",
};

const wideInputStyle = {
  width: "100%",
  padding: "8px 10px",
  borderRadius: 8,
  border: "1px solid #cbd5e1",
  boxSizing: "border-box",
};

const toolbarWrapStyle = {
  display: "flex",
  flexWrap: "wrap",
  justifyContent: "space-between",
  gap: 12,
};

const toolbarGroupStyle = {
  display: "flex",
  flexWrap: "wrap",
  alignItems: "center",
  gap: 8,
};

const thStyle = {
  border: "1px solid #ccc",
  padding: 10,
  background: "#f0f0f0",
  textAlign: "center",
};

const rowHeaderStyle = {
  border: "1px solid #ccc",
  padding: 10,
  background: "#fafafa",
  fontWeight: "bold",
  textAlign: "center",
};

const tdStyle = {
  border: "1px solid #ccc",
  padding: 10,
  textAlign: "center",
};