const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");

const root = path.resolve(__dirname, "..");
const data = JSON.parse(fs.readFileSync(path.join(root, "data", "inventario.json"), "utf8"));
const out = path.join(root, "entrega");
const tmp = path.join(root, ".tmp_xlsx");

fs.mkdirSync(out, { recursive: true });
fs.rmSync(tmp, { recursive: true, force: true });

const escapeXml = (value) => String(value ?? "")
  .replace(/&/g, "&amp;")
  .replace(/</g, "&lt;")
  .replace(/>/g, "&gt;")
  .replace(/"/g, "&quot;");

const money = (value) => value === null || value === undefined ? "" : Number(value).toFixed(2);

const rows = data.items.map((item) => {
  const unitPrice = item.precioVenta;
  const total = unitPrice === null ? null : unitPrice * item.cantidad;
  const inventoryAlert = item.precioVenta === null
    ? "Precio pendiente: validar etiqueta"
    : item.existenciaFisica?.startsWith("2")
      ? "Pocas piezas: revisar reposición"
      : "Inventario suficiente";
  const suggestedAction = item.precioVenta === null
    ? `Confirmar precio con ${item.artesano}`
    : item.existenciaFisica?.startsWith("2")
      ? "Monitorear venta y reposición"
      : "Listo para cierre mensual";
  return [
    item.artesano,
    item.tipo,
    item.categoria,
    item.producto,
    item.existenciaFisica || `${item.cantidad} ${item.unidad}`,
    item.cantidad,
    item.unidad,
    unitPrice === null ? "Pendiente" : unitPrice,
    total === null ? "Pendiente" : total,
    item.precioOrigen,
    item.estado,
    item.prioridad,
    inventoryAlert,
    suggestedAction
  ];
});

const headers = [
  "Artesano/Productor",
  "Tipo",
  "Categoría",
  "Producto",
  "Existencia física",
  "Cantidad de venta",
  "Unidad de venta",
  "Precio de venta",
  "Total estimado",
  "Origen del precio",
  "Estado",
  "Prioridad",
  "Control de inventario",
  "Acción sugerida"
];

const summary = new Map();
for (const row of rows) {
  const name = row[0];
  if (!summary.has(name)) summary.set(name, { total: 0, pendiente: 0 });
  const entry = summary.get(name);
  if (row[8] === "Pendiente") entry.pendiente += 1;
  else entry.total += Number(row[8]);
}

function cell(value, style = 0) {
  if (typeof value === "number") {
    return `<c s="${style}"><v>${value}</v></c>`;
  }
  return `<c s="${style}" t="inlineStr"><is><t>${escapeXml(value)}</t></is></c>`;
}

function row(values, index, style = 0) {
  return `<row r="${index}">${values.map((value) => cell(value, style)).join("")}</row>`;
}

function sheetXml(sheetRows, widths) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>${widths.map((width, i) => `<col min="${i + 1}" max="${i + 1}" width="${width}" customWidth="1"/>`).join("")}</cols>
  <sheetData>${sheetRows.join("")}</sheetData>
</worksheet>`;
}

const workbookFiles = {
  "[Content_Types].xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`,
  "_rels/.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
  "xl/workbook.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Inventario" sheetId="1" r:id="rId1"/>
    <sheet name="Resumen y reflexión" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>`,
  "xl/_rels/workbook.xml.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`,
  "xl/styles.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE7F1E8"/><bgColor indexed="64"/></patternFill></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" applyFont="1" applyFill="1"/></cellXfs>
</styleSheet>`,
  "xl/worksheets/sheet1.xml": sheetXml([
    row(["La Caja de Bienvenida - Inventario Fantasma"], 1, 1),
    row([""], 2),
    row(headers, 3, 1),
    ...rows.map((values, i) => row(values, i + 4))
  ], [24, 14, 14, 26, 18, 14, 14, 16, 16, 24, 14, 12, 30, 28]),
  "xl/worksheets/sheet2.xml": sheetXml([
    row(["Resumen por artesano"], 1, 1),
    row(["Artesano/Productor", "Pago confirmado", "Precios pendientes"], 2, 1),
    ...[...summary.entries()].map(([name, entry], i) => row([name, entry.total, entry.pendiente], i + 3)),
    row([""], 7),
    row(["Preguntas de reflexión"], 8, 1),
    row(["Orden digital", data.reflexion.ordenDigital], 9),
    row(["Rol administrativo", data.reflexion.rolAdministrador], 10),
    row(["Negociación", data.reflexion.negociacion], 11),
    row(["Complemento web", data.complemento.dashboard], 12),
    row(["Cumplimiento del reto", "1) Organiza productos por artesano. 2) Señala productos con precio pendiente o pocas piezas. 3) Calcula el pago estimado por artesano si se vendiera todo, separando datos confirmados de datos pendientes."], 13)
  ], [24, 80, 18])
};

for (const [file, content] of Object.entries(workbookFiles)) {
  const target = path.join(tmp, file);
  fs.mkdirSync(path.dirname(target), { recursive: true });
  fs.writeFileSync(target, content);
}

const xlsxPath = path.join(out, "Inventario_Fantasma_AxT.xlsx");
fs.rmSync(xlsxPath, { force: true });
execFileSync("zip", ["-qr", xlsxPath, "."], { cwd: tmp });

const confirmed = data.items.reduce((sum, item) => sum + (item.precioVenta === null ? 0 : item.precioVenta * item.cantidad), 0);
const pending = data.items.filter((item) => item.precioVenta === null).length;

const reportHtml = `<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <title>Reporte Inventario Fantasma</title>
  <style>
    body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif; color: #18221f; margin: 42px; }
    h1 { font-size: 34px; margin: 0 0 4px; }
    h2 { font-size: 18px; margin-top: 26px; border-bottom: 1px solid #dfe7df; padding-bottom: 6px; }
    p { line-height: 1.45; }
    .kpis { display: grid; grid-template-columns: repeat(3, 1fr); gap: 10px; margin: 22px 0; }
    .kpi { border: 1px solid #dfe7df; padding: 12px; background: #f8fbf7; }
    .kpi span { display: block; color: #62706a; font-size: 11px; text-transform: uppercase; font-weight: 700; }
    .kpi strong { display: block; font-size: 24px; margin-top: 6px; }
    table { width: 100%; border-collapse: collapse; margin-top: 12px; font-size: 12px; }
    th, td { border: 1px solid #dfe7df; padding: 8px; text-align: left; vertical-align: top; }
    th { background: #e7f1e8; }
    .warn { color: #ad3f56; font-weight: 700; }
    .small { color: #62706a; font-size: 12px; }
    .answer { margin: 12px 0 0; }
    .answer strong { color: #2f6b4f; }
    .note { border-left: 4px solid #2f6b4f; background: #f4faf5; padding: 10px 12px; }
  </style>
</head>
<body>
  <p class="small">Acciones por la Tierra A.C. | Selección de Servicio Social</p>
  <h1>La Caja de Bienvenida</h1>
  <p>Propuesta de organización para resolver el Inventario Fantasma con control de datos incompletos, existencias y pagos estimados.</p>

  <section class="kpis">
    <div class="kpi"><span>Valor confirmado</span><strong>$${confirmed.toLocaleString("es-MX")} MXN</strong></div>
    <div class="kpi"><span>Productos registrados</span><strong>${data.items.length}</strong></div>
    <div class="kpi"><span>Alertas</span><strong>${pending} precio pendiente</strong></div>
  </section>

  <h2>Inventario base</h2>
  <table>
    <thead><tr>${headers.slice(0, 11).map((h) => `<th>${h}</th>`).join("")}</tr></thead>
    <tbody>
      ${rows.map((r) => `<tr>${r.slice(0, 11).map((value) => `<td class="${value === "Pendiente" ? "warn" : ""}">${escapeXml(value)}</td>`).join("")}</tr>`).join("")}
    </tbody>
  </table>

  <h2>Criterio de cierre</h2>
  <p>El pago confirmado si se vendiera todo es de $${confirmed.toLocaleString("es-MX")} MXN. El total final de Hilos de Luna queda abierto hasta validar el precio de los 2 rebozos sin etiqueta. Para evitar errores, el formato separa datos confirmados de datos pendientes.</p>

  <h2>Cómo responde a los puntos solicitados</h2>
  <p><strong>1. Organización por artesano:</strong> el inventario separa productos por colectivo, productor o vivero, indicando categoría, existencia física, unidad de venta, precio y estado.</p>
  <p><strong>2. Control de inventario:</strong> se marcan productos con datos pendientes y productos con pocas piezas, como los rebozos, para decidir si se valida precio, se repone o se da seguimiento.</p>
  <p><strong>3. Pago por artesano:</strong> se calcula el total confirmado por cada artesano si se vendiera todo. Cuando falta un precio, el total queda abierto para no mezclar estimaciones con datos confirmados.</p>

  <h2>Complemento web</h2>
  <p class="note">${escapeXml(data.complemento.dashboard)}</p>

  <h2>Preguntas de reflexión</h2>
  <p class="answer"><strong>1. Orden digital.</strong> ${escapeXml(data.reflexion.ordenDigital)}</p>
  <p class="answer"><strong>2. Precio justo.</strong> ${escapeXml(data.reflexion.rolAdministrador)}</p>
  <p class="answer"><strong>3. Negociación.</strong> ${escapeXml(data.reflexion.negociacion)}</p>
</body>
</html>`;

const reportHtmlPath = path.join(out, "Reporte_Inventario_Fantasma_AxT.html");
const pdfPath = path.join(out, "Reporte_Inventario_Fantasma_AxT.pdf");
fs.writeFileSync(reportHtmlPath, reportHtml);

function createPdf() {
  try {
    execFileSync("cupsfilter", ["-m", "application/pdf", reportHtmlPath], { stdio: ["ignore", fs.openSync(pdfPath, "w"), "ignore"] });
    if (fs.statSync(pdfPath).size > 0) return true;
  } catch (error) {
    fs.rmSync(pdfPath, { force: true });
  }

  const chrome = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome";
  if (!fs.existsSync(chrome)) return false;

  execFileSync(chrome, [
    "--headless",
    "--disable-gpu",
    "--no-pdf-header-footer",
    `--print-to-pdf=${pdfPath}`,
    `file://${reportHtmlPath.replace(/ /g, "%20")}`
  ]);

  return fs.existsSync(pdfPath) && fs.statSync(pdfPath).size > 0;
}

try {
  createPdf();
} catch (error) {
  console.warn("No se pudo generar PDF con cupsfilter. Se dejo el HTML listo:", reportHtmlPath);
}

fs.rmSync(tmp, { recursive: true, force: true });
console.log(`Generado: ${xlsxPath}`);
console.log(`Generado: ${pdfPath}`);
