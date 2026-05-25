// =============================================================================
// SIMULACIÓN XLSX — Resultados del piloto webinar Cumplo
// 5 sábanas con embudo, atribución, cohortes, email sequence, ingresos
// =============================================================================
const ExcelJS = require("exceljs");

const wb = new ExcelJS.Workbook();
wb.creator = "EV2 Inbound - Cumplo Webinar";
wb.created = new Date();

// ─── ESTILOS COMUNES ───
const COLOR = {
  primary: "FF1F3864", secondary: "FF2E5090",
  accent: "FF1D9E75", amber: "FFBA7517", warning: "FFF0A500",
  bgAccent: "FFE6F8F2", bgAmber: "FFFFF8E8", bgLight: "FFF4F6FB",
  bgRisk: "FFFCEBEB", white: "FFFFFFFF",
};

function styleHeader(cells) {
  cells.font = { name: "Arial", size: 11, bold: true, color: { argb: COLOR.white } };
  cells.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
  cells.fill = { type: "pattern", pattern: "solid", fgColor: { argb: COLOR.primary } };
  cells.border = {
    top: { style: "thin", color: { argb: "FFCCCCCC" } },
    bottom: { style: "thin", color: { argb: "FFCCCCCC" } },
    left: { style: "thin", color: { argb: "FFCCCCCC" } },
    right: { style: "thin", color: { argb: "FFCCCCCC" } },
  };
}
function styleDataRow(row, isAlt = false) {
  row.eachCell(cell => {
    cell.font = { name: "Arial", size: 10 };
    cell.alignment = { vertical: "middle", wrapText: true };
    cell.fill = { type: "pattern", pattern: "solid",
                  fgColor: { argb: isAlt ? COLOR.bgLight : COLOR.white } };
    cell.border = {
      top: { style: "thin", color: { argb: "FFEEEEEE" } },
      bottom: { style: "thin", color: { argb: "FFEEEEEE" } },
      left: { style: "thin", color: { argb: "FFEEEEEE" } },
      right: { style: "thin", color: { argb: "FFEEEEEE" } },
    };
  });
}
function styleTotalRow(row) {
  row.eachCell(cell => {
    cell.font = { name: "Arial", size: 10, bold: true, color: { argb: COLOR.primary } };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: COLOR.bgAccent } };
    cell.alignment = { vertical: "middle", wrapText: true };
  });
}

// ═══════ HOJA 1 — EMBUDO DÍA A DÍA ═══════
const sh1 = wb.addWorksheet("1 · Embudo día a día", { properties: { tabColor: { argb: COLOR.primary } } });
sh1.columns = [
  { header: "Día (relativo a webinar)", key: "dia", width: 22 },
  { header: "Fase", key: "fase", width: 22 },
  { header: "Impresiones", key: "impr", width: 14 },
  { header: "Clics", key: "clics", width: 12 },
  { header: "CTR", key: "ctr", width: 10 },
  { header: "Descargas PDF", key: "pdf", width: 14 },
  { header: "Inscripciones", key: "ins", width: 14 },
  { header: "Asistentes", key: "asist", width: 12 },
  { header: "Inversiones nuevas", key: "inv", width: 16 },
  { header: "Capital movilizado CLP", key: "cap", width: 22 },
];
styleHeader(sh1.getRow(1));
sh1.getRow(1).height = 36;

const embudoData = [
  ["D-14", "Lanzamiento campaña", 30000, 580, "1,93%", 180, 90, 0, 0, 0],
  ["D-13", "Optimización creatives", 35000, 720, "2,06%", 230, 115, 0, 0, 0],
  ["D-12", "Push LinkedIn orgánico", 32000, 640, "2,00%", 200, 100, 0, 0, 0],
  ["D-11", "Email mid-funnel base EV1", 28000, 560, "2,00%", 175, 130, 0, 0, 0],
  ["D-10", "IG Stories + Meta Ads", 38000, 770, "2,03%", 245, 150, 0, 0, 0],
  ["D-9", "Pico orgánico", 32000, 660, "2,06%", 210, 130, 0, 0, 0],
  ["D-8", "Retargeting Meta", 35000, 700, "2,00%", 220, 135, 0, 0, 0],
  ["D-7", "Email recordatorio inscritos", 33000, 670, "2,03%", 215, 135, 0, 0, 0],
  ["D-6", "Push final top funnel", 30000, 600, "2,00%", 190, 110, 0, 0, 0],
  ["D-5", "WhatsApp ManyChat blast", 32000, 640, "2,00%", 205, 105, 0, 0, 0],
  ["D-4", "Retargeting de últimos visitantes", 29000, 580, "2,00%", 185, 90, 0, 0, 0],
  ["D-3", "Email recordatorio inscritos", 28000, 560, "2,00%", 175, 75, 0, 0, 0],
  ["D-2", "Email temario detallado", 25000, 500, "2,00%", 160, 60, 0, 0, 0],
  ["D-1", "Email \"mañana es el día\"", 18000, 360, "2,00%", 110, 35, 0, 0, 0],
  ["D-0", "Email D-0 1h antes + Webinar EN VIVO", 17000, 350, "2,06%", 95, 20, 632, 12, 3600000],
  ["D+1", "Email replay (A/B)", 0, 0, "—", 16, 0, 0, 18, 5040000],
  ["D+2", "Replay visualizaciones espontáneas", 0, 0, "—", 12, 0, 0, 15, 4200000],
  ["D+3", "Email 5 takeaways + PDF resumen", 0, 0, "—", 14, 0, 0, 22, 6160000],
  ["D+4", "Visualizaciones replay continúan", 0, 0, "—", 8, 0, 0, 14, 3920000],
  ["D+5", "Mid-week push reactivación", 0, 0, "—", 10, 0, 0, 18, 5040000],
  ["D+6", "Email casos reales (asistentes)", 0, 0, "—", 6, 0, 0, 16, 4480000],
  ["D+7", "Email CTA \"¿listo para invertir?\"", 0, 0, "—", 8, 0, 0, 47, 14160000],
  ["D+8", "Goteo post-CTA", 0, 0, "—", 4, 0, 0, 12, 3360000],
  ["D+10", "Retargeting Meta a asist. sin conv.", 5000, 100, "2,00%", 22, 0, 0, 14, 3920000],
  ["D+14", "Última invitación email", 0, 0, "—", 6, 0, 0, 19, 5320000],
];

embudoData.forEach((row, i) => {
  const r = sh1.addRow(row);
  styleDataRow(r, i % 2 === 1);
  // Format numbers
  r.getCell(3).numFmt = "#,##0";
  r.getCell(4).numFmt = "#,##0";
  r.getCell(6).numFmt = "#,##0";
  r.getCell(7).numFmt = "#,##0";
  r.getCell(8).numFmt = "#,##0";
  r.getCell(9).numFmt = "#,##0";
  r.getCell(10).numFmt = "$#,##0";
});

// Total row
const sumImpr = embudoData.reduce((s, r) => s + r[2], 0);
const sumClics = embudoData.reduce((s, r) => s + r[3], 0);
const sumPdf = embudoData.reduce((s, r) => s + r[5], 0);
const sumIns = embudoData.reduce((s, r) => s + r[6], 0);
const sumAsist = embudoData.reduce((s, r) => s + r[7], 0);
const sumInv = embudoData.reduce((s, r) => s + r[8], 0);
const sumCap = embudoData.reduce((s, r) => s + r[9], 0);

const totalRow = sh1.addRow(["TOTAL", "Resumen 30 días", sumImpr, sumClics,
  (sumClics / sumImpr * 100).toFixed(2) + "%", sumPdf, sumIns, sumAsist, sumInv, sumCap]);
styleTotalRow(totalRow);
totalRow.getCell(3).numFmt = "#,##0";
totalRow.getCell(4).numFmt = "#,##0";
totalRow.getCell(6).numFmt = "#,##0";
totalRow.getCell(7).numFmt = "#,##0";
totalRow.getCell(8).numFmt = "#,##0";
totalRow.getCell(9).numFmt = "#,##0";
totalRow.getCell(10).numFmt = "$#,##0";

sh1.views = [{ state: "frozen", ySplit: 1 }];

// ═══════ HOJA 2 — ATRIBUCIÓN W-SHAPED ═══════
const sh2 = wb.addWorksheet("2 · Atribución W-shaped", { properties: { tabColor: { argb: COLOR.accent } } });
sh2.columns = [
  { header: "Touchpoint del journey", key: "tp", width: 32 },
  { header: "Rol en W-shaped", key: "rol", width: 22 },
  { header: "% Crédito asignado", key: "pct", width: 18 },
  { header: "Inversiones atribuidas", key: "inv", width: 20 },
  { header: "Capital atribuido CLP", key: "cap", width: 24 },
  { header: "Justificación", key: "just", width: 50 },
];
styleHeader(sh2.getRow(1));
sh2.getRow(1).height = 36;

const atribData = [
  ["Meta Ads (Awareness)", "Primer touch crítico", "30%", 71, 20151000,
   "Captador inicial del lead. Sin este touch, no hay journey."],
  ["Lead Magnet PDF", "Nutrición pre-webinar", "3%", 7, 2015100,
   "Reduce barrera de entrada, pero no es momento crítico."],
  ["Inscripción al webinar", "Creación de lead crítico", "30%", 71, 20151000,
   "Marca conversión de visitante a lead calificado."],
  ["Recordatorios D-7 / D-2", "Nutrición intermedia", "4%", 9, 2686800,
   "Importantes pero no únicas: refuerzo de memoria."],
  ["Asistencia al webinar", "Creación de oportunidad crítica", "30%", 71, 20151000,
   "El evento bisagra que multiplica 8x la conversión vs no-asistentes."],
  ["Email D+3 / D+7 / D+14", "Cierre post-webinar", "3%", 7, 2015100,
   "Cierre comercial. Aunque dispara la acción, sin webinar no convierte solo."],
];

atribData.forEach((row, i) => {
  const r = sh2.addRow(row);
  styleDataRow(r, i % 2 === 1);
  r.getCell(4).numFmt = "#,##0";
  r.getCell(5).numFmt = "$#,##0";
  if (row[1].includes("crítico")) {
    r.eachCell(c => {
      c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: COLOR.bgAccent } };
      c.font = { name: "Arial", size: 10, bold: true, color: { argb: COLOR.primary } };
    });
  }
});

const totalAtrib = sh2.addRow(["TOTAL atribuido", "100%", "100%", 236, 67170000,
  "Modelo W-shaped (30-30-30-10) implementado en HubSpot Marketing Hub."]);
styleTotalRow(totalAtrib);
totalAtrib.getCell(4).numFmt = "#,##0";
totalAtrib.getCell(5).numFmt = "$#,##0";

sh2.views = [{ state: "frozen", ySplit: 1 }];

// Nota metodológica
sh2.addRow([]);
sh2.addRow(["NOTA METODOLÓGICA"]);
sh2.getRow(sh2.lastRow.number).font = { name: "Arial", size: 11, bold: true, color: { argb: COLOR.primary } };
const notaRow = sh2.addRow(["El modelo W-shaped asigna 30% a 3 hitos críticos del journey (primer contacto, creación de lead, creación de oportunidad) y 10% al resto. Modelo implementado nativamente en HubSpot Marketing Hub. Caso documentado Heeet (2026) reporta 34% de crédito de pipeline atribuido a webinars bajo W-shaped vs <5% bajo last-click.",
                            "", "", "", "", ""]);
sh2.mergeCells(`A${notaRow.number}:F${notaRow.number}`);
notaRow.getCell(1).font = { name: "Arial", size: 10, italic: true, color: { argb: COLOR.muted } };
notaRow.getCell(1).alignment = { wrapText: true, vertical: "top" };
notaRow.height = 60;

// ═══════ HOJA 3 — COHORTES ═══════
const sh3 = wb.addWorksheet("3 · Cohortes y lift", { properties: { tabColor: { argb: COLOR.amber } } });
sh3.columns = [
  { header: "Cohorte", key: "cohorte", width: 38 },
  { header: "Tamaño", key: "tam", width: 12 },
  { header: "Tasa conv. 1ra inv.", key: "tasa", width: 18 },
  { header: "Inversores nuevos", key: "inv", width: 16 },
  { header: "Ticket promedio CLP", key: "ticket", width: 20 },
  { header: "Capital movilizado CLP", key: "cap", width: 22 },
  { header: "Lift vs baseline", key: "lift", width: 16 },
];
styleHeader(sh3.getRow(1));
sh3.getRow(1).height = 36;

const cohortData = [
  ["Asistentes vivo engaged ≥30 min", 331, "32,0%", 106, 340000, 36040000, "8,0x"],
  ["Asistentes vivo <30 min", 301, "11,0%", 33, 240000, 7920000, "2,8x"],
  ["Asistentes replay D+1 a D+7", 411, "14,0%", 58, 260000, 15080000, "3,5x"],
  ["Recuperados latentes EV1 (asistieron)", 47, "38,0%", 18, 290000, 5220000, "9,5x"],
  ["Inscritos no-asistentes", 537, "3,9%", 21, 180000, 3780000, "baseline"],
  ["Descargas PDF no inscritos", 1350, "1,2%", 16, 160000, 2560000, "0,3x"],
];

cohortData.forEach((row, i) => {
  const r = sh3.addRow(row);
  styleDataRow(r, i % 2 === 1);
  r.getCell(2).numFmt = "#,##0";
  r.getCell(4).numFmt = "#,##0";
  r.getCell(5).numFmt = "$#,##0";
  r.getCell(6).numFmt = "$#,##0";
  // highlight top cohort
  if (i === 0 || i === 3) {
    r.eachCell(c => {
      c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: COLOR.bgAccent } };
      c.font = { name: "Arial", size: 10, bold: true, color: { argb: COLOR.primary } };
    });
  }
});

const totalCoh = sh3.addRow(["TOTAL primeras inversiones atribuidas",
  cohortData.reduce((s, r) => s + r[1], 0), "—",
  cohortData.reduce((s, r) => s + r[3], 0), "—",
  cohortData.reduce((s, r) => s + r[5], 0), "—"]);
styleTotalRow(totalCoh);
totalCoh.getCell(2).numFmt = "#,##0";
totalCoh.getCell(4).numFmt = "#,##0";
totalCoh.getCell(6).numFmt = "$#,##0";

sh3.views = [{ state: "frozen", ySplit: 1 }];

// ═══════ HOJA 4 — EMAIL SEQUENCE ═══════
const sh4 = wb.addWorksheet("4 · Email sequence", { properties: { tabColor: { argb: COLOR.secondary } } });
sh4.columns = [
  { header: "#", key: "num", width: 6 },
  { header: "Email", key: "email", width: 36 },
  { header: "Día", key: "dia", width: 10 },
  { header: "Audiencia", key: "aud", width: 12 },
  { header: "Open Rate", key: "or", width: 12 },
  { header: "CTR", key: "ctr", width: 10 },
  { header: "Acción generada", key: "acc", width: 30 },
  { header: "Estado", key: "est", width: 12 },
];
styleHeader(sh4.getRow(1));
sh4.getRow(1).height = 36;

const emailData = [
  [1, "\"Te invito al webinar\" base EV1", "D-7", 412, "51,0%", "28,0%", "65 inscritos", "OK"],
  [2, "Welcome inscritos", "D-7", 1580, "64,0%", "—", "refuerzo memoria", "OK"],
  [3, "D-2 \"Temario detallado\"", "D-2", 1580, "48,0%", "12,0%", "refuerzo memoria", "OK"],
  [4, "D-0 \"1h antes\" ★ MAYOR IMPACTO", "D-0", 1580, "71,0%", "41,0%", "632 asistencia", "⭐ Peak"],
  [5, "D+1 Grabación a asistentes", "D+1", 632, "58,0%", "22,0%", "81 re-visitas replay", "OK"],
  [6, "D+1 Grabación a no-asistentes", "D+1", 948, "39,0%", "18,0%", "330 vieron replay", "OK"],
  [7, "D+3 \"5 takeaways + PDF resumen\"", "D+3", 1043, "44,0%", "19,0%", "87 CTA inversión", "OK"],
  [8, "D+7 \"¿Listo para invertir?\" ★ CTA", "D+7", 1043, "32,0%", "14,0%", "47 invirtieron", "⭐ KPI"],
  [9, "D+14 \"Última invitación\"", "D+14", 807, "26,0%", "9,0%", "22 invirtieron", "OK"],
];

emailData.forEach((row, i) => {
  const r = sh4.addRow(row);
  styleDataRow(r, i % 2 === 1);
  r.getCell(4).numFmt = "#,##0";
  // highlight peak emails
  if (row[7].includes("Peak") || row[7].includes("KPI")) {
    r.eachCell(c => {
      c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: COLOR.bgAmber } };
      c.font = { name: "Arial", size: 10, bold: true, color: { argb: COLOR.amber } };
    });
  }
});

sh4.views = [{ state: "frozen", ySplit: 1 }];

// ═══════ HOJA 5 — RESUMEN EJECUTIVO + KPIs ═══════
const sh5 = wb.addWorksheet("5 · Resumen ejecutivo", { properties: { tabColor: { argb: COLOR.warning } } });

sh5.getColumn(1).width = 38;
sh5.getColumn(2).width = 18;
sh5.getColumn(3).width = 18;
sh5.getColumn(4).width = 16;
sh5.getColumn(5).width = 16;

// Título
sh5.getCell("A1").value = "RESUMEN EJECUTIVO — PILOTO WEBINAR CUMPLO";
sh5.getCell("A1").font = { name: "Arial", size: 16, bold: true, color: { argb: COLOR.primary } };
sh5.mergeCells("A1:E1");
sh5.getRow(1).height = 28;

// Subtitle
sh5.getCell("A2").value = '"Tu primera inversión en Cumplo: cómo elegir entre Tokens e Inversión Directa sin perderte"';
sh5.getCell("A2").font = { name: "Arial", size: 11, italic: true, color: { argb: COLOR.muted } };
sh5.mergeCells("A2:E2");

sh5.addRow([]);

// Tabla KPIs
sh5.getCell("A4").value = "Indicador";
sh5.getCell("B4").value = "Tipo";
sh5.getCell("C4").value = "Meta";
sh5.getCell("D4").value = "Resultado";
sh5.getCell("E4").value = "Estado";
const headerRow = sh5.getRow(4);
styleHeader(headerRow);
headerRow.height = 28;

const kpisData = [
  ["CTR de ads (Meta + LinkedIn)", "Captación", "≥1,5%", "2,02%", "Cumple"],
  ["CPL al lead magnet PDF", "Captación", "≤$1.500 CLP", "$1.194 CLP", "Cumple"],
  ["Descargas del Lead Magnet", "Captación", "≥2.500", "2.930", "Cumple"],
  ["Inscripciones totales webinar", "Activación", "≥1.200", "1.580", "Cumple"],
  ["Tasa de asistencia en vivo", "Activación", "≥35%", "40,0%", "Cumple"],
  ["Retención webinar ≥30 min", "Engagement", "≥45%", "52,4%", "Cumple"],
  ["Clic en CTA durante webinar", "Engagement", "—", "39,5%", "Referencia"],
  ["⭐ Primeras inversiones atribuidas", "Conversión", "≥150", "236", "Cumple"],
  ["⭐ Capital movilizado atribuido", "Conversión", "≥$30M CLP", "$67,2M CLP", "Cumple"],
  ["⭐ ROAS sobre capital movilizado", "Conversión", "≥10x", "17,7x", "Cumple"],
  ["Recuperación de latentes EV1 (171)", "Recuperación", "≥25%", "10,5%", "NO cumple"],
  ["Open Rate promedio email sequence", "Email", "—", "48,1%", "Referencia"],
  ["CTR promedio email sequence", "Email", "—", "20,4%", "Referencia"],
];

kpisData.forEach((row, i) => {
  const r = sh5.addRow(row);
  styleDataRow(r, i % 2 === 1);
  // Estado coloring
  const estadoCell = r.getCell(5);
  if (row[4] === "Cumple") {
    estadoCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: COLOR.bgAccent } };
    estadoCell.font = { name: "Arial", size: 10, bold: true, color: { argb: COLOR.accent } };
  } else if (row[4] === "NO cumple") {
    estadoCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: COLOR.bgRisk } };
    estadoCell.font = { name: "Arial", size: 10, bold: true, color: { argb: "FFA32D2D" } };
  } else {
    estadoCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: COLOR.bgLight } };
  }
  estadoCell.alignment = { horizontal: "center", vertical: "middle" };
  if (row[0].startsWith("⭐")) {
    r.eachCell(c => {
      c.font = { name: "Arial", size: 10, bold: true, color: { argb: COLOR.amber } };
    });
  }
});

// Hallazgos
sh5.addRow([]);
sh5.addRow(["HALLAZGOS CLAVE"]);
sh5.getRow(sh5.lastRow.number).font = { name: "Arial", size: 13, bold: true, color: { argb: COLOR.primary } };

const hallazgos = [
  "1. El webinar es el evento bisagra. Asistentes engaged ≥30 min convierten al 32% vs 1,2% baseline = 26x lift.",
  "2. Persona Camila lidera el top funnel. CTR 2,20% y CPL $926 — escalar presupuesto en este segmento.",
  "3. Email D-0 (1h antes) es el touchpoint más potente. 71% OR · 41% CTR. El problema no es interés: es recordatorio.",
  "4. Latentes EV1 quedaron bajo expectativa (10,5% vs 25% meta). Hipótesis: el ángulo \"primera inversión\" no calza con quienes ya superaron esa duda. Próxima edición debe segmentarlos con ángulo diferente.",
];
hallazgos.forEach(h => {
  const r = sh5.addRow([h]);
  sh5.mergeCells(`A${r.number}:E${r.number}`);
  r.getCell(1).font = { name: "Arial", size: 10, color: { argb: COLOR.body } };
  r.getCell(1).alignment = { wrapText: true, vertical: "top" };
  r.height = 32;
});

sh5.addRow([]);
sh5.addRow(["PROPUESTAS DE MEJORA"]);
sh5.getRow(sh5.lastRow.number).font = { name: "Arial", size: 13, bold: true, color: { argb: COLOR.primary } };

const propuestas = [
  "1. Segunda edición de webinar específica para latentes EV1 con ángulo 'operaciones premium' (impacto: +15pts).",
  "2. Optimizar bloque 'riesgo y default' (min 40-44) con visualización interactiva (impacto: -5pts drop-off).",
  "3. Reasignar 60% del presupuesto LinkedIn a Meta lookalikes de Camila (impacto: CPL -18%).",
  "4. Agregar email D+5 adicional con caso real Felipe Lagos (impacto: +8 inversiones).",
  "5. Agregar SMS recordatorio 15 min antes del webinar para complementar el email D-0 (impacto: +6pts asistencia).",
];
propuestas.forEach(pp => {
  const r = sh5.addRow([pp]);
  sh5.mergeCells(`A${r.number}:E${r.number}`);
  r.getCell(1).font = { name: "Arial", size: 10, color: { argb: COLOR.body } };
  r.getCell(1).alignment = { wrapText: true, vertical: "top" };
  r.height = 32;
});

sh5.views = [{ state: "frozen", ySplit: 4 }];

// ═══════ GUARDAR ═══════
wb.xlsx.writeFile("Simulacion_Webinar_Cumplo.xlsx").then(() => {
  console.log("OK Simulación XLSX generada: Simulacion_Webinar_Cumplo.xlsx");
});
