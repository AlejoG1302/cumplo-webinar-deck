// =============================================================================
// GENERADOR DE INFORME EV2 — Webinar Cumplo como Lead Magnet
// Pauta MKA1215_EP2: Arial 11, interlineado 1.5, máx 5 páginas, 6 apartados
// =============================================================================
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, VerticalAlign, PageNumber, PageBreak, LevelFormat,
  ExternalHyperlink, ImageRun
} = require("docx");

// ─── COLORES Y CONSTANTES ───
const COLORS = {
  h1: "1F3864", h2: "2E5090", body: "333333", muted: "666666", light: "AAAAAA",
  white: "FFFFFF", token: "1D9E75", directa: "BA7517", warning: "F0A500",
  meta: "3B8BD4", email: "BA7517", whatsapp: "639922", linkedin: "0A66C2",
  tblHeader: "1F3864", tblRow: "FAFBFD", tblRowAlt: "EFF3FB",
  cumpleBg: "E6F8F2", cumpleTx: "0F6E56",
  starBg: "FFF8E8", starTx: "996A00",
  riskBg: "FCEBEB", riskTx: "A32D2D",
  attrW1: "1F3864", attrW2: "1D9E75", attrW3: "BA7517", attrW4: "AAAAAA",
};
const FONT = "Arial";
// Arial 11 = 22 half-points; interlineado 1.5 = 360 twips
const SZ = { body: 22, sm: 18, xs: 16, h1: 28, h2: 24, title: 32 };
const LINE_1_5 = 360;
const TBL_W = 9026;

const BORDER_NONE = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const BORDER_LIGHT = { style: BorderStyle.SINGLE, size: 1, color: "DDDDDD" };
const NO_BORDERS = { top: BORDER_NONE, bottom: BORDER_NONE, left: BORDER_NONE, right: BORDER_NONE };
const LIGHT_BORDERS = { top: BORDER_LIGHT, bottom: BORDER_LIGHT, left: BORDER_LIGHT, right: BORDER_LIGHT };
const CELL_MAR = { top: 80, bottom: 80, left: 120, right: 120 };

// ─── HELPERS ───
function t(text, opts = {}) {
  return new TextRun({
    text, font: FONT,
    size: opts.sz || SZ.body,
    bold: opts.b, italics: opts.i, color: opts.c,
    underline: opts.u ? {} : undefined,
    break: opts.br,
  });
}
function ts(text, opts = {}) { return t(text, { ...opts, sz: SZ.sm }); }

function p(runs, opts = {}) {
  return new Paragraph({
    spacing: { before: 60, after: 60, line: LINE_1_5 },
    alignment: opts.align || AlignmentType.JUSTIFIED,
    indent: opts.noIndent ? undefined : (opts.indent || { firstLine: 360 }),
    children: Array.isArray(runs) ? runs : [t(runs)],
  });
}

function h1(text) {
  return new Paragraph({
    spacing: { before: 200, after: 80, line: LINE_1_5 },
    children: [t(text, { b: true, c: COLORS.h1, sz: SZ.h1 })],
  });
}
function h2(text) {
  return new Paragraph({
    spacing: { before: 140, after: 60, line: LINE_1_5 },
    children: [t(text, { b: true, c: COLORS.h2, sz: SZ.h2 })],
  });
}
function bullet(text) {
  return new Paragraph({
    spacing: { before: 40, after: 40, line: LINE_1_5 },
    indent: { left: 360, hanging: 240 },
    children: [t("• ", { c: COLORS.h2, b: true }), ...(Array.isArray(text) ? text : [t(text)])],
  });
}
function spacer(before = 80) { return new Paragraph({ spacing: { before }, children: [] }); }

// ─── TABLE HELPERS ───
function headerCell(text, width, opts = {}) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    shading: { fill: COLORS.tblHeader, type: ShadingType.CLEAR },
    borders: NO_BORDERS, margins: CELL_MAR,
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({
      alignment: opts.center ? AlignmentType.CENTER : AlignmentType.LEFT,
      children: [ts(text, { b: true, c: COLORS.white })],
    })],
  });
}
function dataCell(text, width, opts = {}) {
  const fill = opts.fill || COLORS.tblRow;
  const runs = typeof text === "string"
    ? [ts(text, { c: opts.color || COLORS.body, b: opts.bold })]
    : text;
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    shading: { fill, type: ShadingType.CLEAR },
    borders: LIGHT_BORDERS, margins: CELL_MAR,
    verticalAlign: VerticalAlign.TOP,
    children: [new Paragraph({
      alignment: opts.center ? AlignmentType.CENTER : (opts.justify ? AlignmentType.JUSTIFIED : AlignmentType.LEFT),
      children: runs,
    })],
  });
}
function badgeCell(text, width, bgColor, txColor) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    shading: { fill: bgColor, type: ShadingType.CLEAR },
    borders: LIGHT_BORDERS, margins: CELL_MAR,
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [ts(text, { b: true, c: txColor })] })],
  });
}

// ═══════════════════════════════════════════════════════════════════════════════
// DOCUMENTO
// ═══════════════════════════════════════════════════════════════════════════════
const doc = new Document({
  styles: {
    default: { document: { run: { font: FONT, size: SZ.body } } },
  },
  sections: [{
    properties: {
      page: {
        size: { width: 11906, height: 16838 }, // A4
        margin: { top: 1200, right: 1200, bottom: 1200, left: 1200 },
      },
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          alignment: AlignmentType.RIGHT,
          children: [
            t("Cumplo Inversionistas · Webinar como Lead Magnet · EV2 MKA1215 · ", { c: COLORS.light, sz: SZ.xs }),
            new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: SZ.xs, color: COLORS.light }),
            t(" / ", { c: COLORS.light, sz: SZ.xs }),
            new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT, size: SZ.xs, color: COLORS.light }),
          ],
        })],
      }),
    },
    children: [

      // ═══════ PORTADA INSTITUCIONAL ═══════
      new Paragraph({
        spacing: { before: 1200, after: 200 }, alignment: AlignmentType.CENTER,
        children: [t("DuocUC · Escuela de Administración y Negocios", { b: true, c: COLORS.h1, sz: SZ.body })],
      }),
      new Paragraph({
        spacing: { before: 100, after: 600 }, alignment: AlignmentType.CENTER,
        children: [t("Inbound Marketing III · MKA1215", { c: COLORS.muted, sz: SZ.body })],
      }),
      new Paragraph({
        spacing: { before: 600, after: 200 }, alignment: AlignmentType.CENTER,
        children: [t("Evaluación Parcial N°2", { c: COLORS.muted, sz: SZ.body })],
      }),
      new Paragraph({
        spacing: { before: 100, after: 200 }, alignment: AlignmentType.CENTER,
        children: [t("Informes Analíticos y Webinars Efectivos", { b: true, c: COLORS.h1, sz: SZ.title })],
      }),
      new Paragraph({
        spacing: { before: 200, after: 600 }, alignment: AlignmentType.CENTER,
        children: [t("Caso: Cumplo Inversionistas — Webinar como Lead Magnet", { i: true, c: COLORS.h2, sz: SZ.h2 })],
      }),
      new Paragraph({
        spacing: { before: 1200, after: 80 }, alignment: AlignmentType.CENTER,
        children: [t("Integrantes", { b: true, c: COLORS.muted, sz: SZ.sm })],
      }),
      new Paragraph({
        spacing: { before: 60, after: 60 }, alignment: AlignmentType.CENTER,
        children: [t("Alejandro Mira", { c: COLORS.body, sz: SZ.body })],
      }),
      new Paragraph({
        spacing: { before: 60, after: 60 }, alignment: AlignmentType.CENTER,
        children: [t("[Integrante 2] · [Integrante 3] · [Integrante 4]", { c: COLORS.muted, sz: SZ.body })],
      }),
      new Paragraph({
        spacing: { before: 400, after: 60 }, alignment: AlignmentType.CENTER,
        children: [t("Docente: [Nombre del docente]", { c: COLORS.body, sz: SZ.body })],
      }),
      new Paragraph({
        spacing: { before: 60, after: 60 }, alignment: AlignmentType.CENTER,
        children: [t("Semana 10 · 2026", { c: COLORS.muted, sz: SZ.body })],
      }),
      new Paragraph({ children: [new PageBreak()] }),

      // ═══════ 1. INTRODUCCIÓN Y CONTEXTO ═══════
      h1("1. Introducción y contexto de campaña"),

      p("Cumplo es la plataforma chilena de financiamiento colaborativo con mayor trayectoria del mercado, con USD 3.300 millones financiados, más de 7.200 pymes apoyadas y una tasa histórica de default de 0,45% (Cumplo, 2025). La presente evaluación da continuidad al trabajo realizado en la EP1, donde se diseñó una estrategia conversacional que generó 241 registros y 70 primeras inversiones efectivas (29,05% de conversión), movilizando $20,76M CLP con un ROAS de 7,7x sobre capital."),

      p("La oportunidad estratégica que aborda esta EP2 surge de un diagnóstico concreto: del piloto de EP1, 171 personas se registraron en la plataforma pero no completaron su primera inversión. Esta base latente representa intención sin acción — el principal punto de fricción del journey inbound de Cumplo Inversionistas. Las hipótesis sobre las causas, validadas con las preguntas frecuentes publicadas por Cumplo y las objeciones recurrentes detectadas en EP1, son: (a) dificultad para elegir entre Tokens e Inversión Directa, (b) percepción de riesgo sobre el capital, y (c) ausencia de acompañamiento experto en el momento de la decisión."),

      p("El objetivo de conversión definido es aumentar la tasa registrado → primer inversor desde 29,05% (baseline EP1) hasta al menos 45% en una ventana de 30 días post-evento, utilizando un webinar gratuito como lead magnet central y eje del journey de nutrición. El público objetivo combina tres personas: Camila (32, profesional ahorradora, Santiago) como segmento primario; Matías (38, emprendedor curioso, Concepción) como secundario; y Roberto (54, conservador escéptico, Las Condes) como terciario. La distribución de campaña prioriza las dos primeras."),

      // ═══════ 2. DISEÑO DEL WEBINAR ═══════
      h1("2. Diseño del webinar"),

      p("El webinar se titula \"Tu primera inversión en Cumplo: cómo elegir entre Tokens e Inversión Directa sin perderte\" y opera bajo el hashtag #PrimeraInversiónConCumplo. El concepto creativo se construye sobre tres principios: lenguaje claro sin jerga financiera dura, ejemplos chilenos concretos, y formato sincrónico con Q&A abierto para neutralizar la percepción de \"presentación de ventas disfrazada\"."),

      p("El formato definido es en vivo vía Zoom Webinar (capacidad 1.000 asistentes) con transmisión simultánea por YouTube Live y LinkedIn Live, lo que permite capturar audiencia en tres ecosistemas distintos sin fragmentar el evento. La duración es 45 minutos de contenido más 15 minutos de Q&A. El día y hora escogidos son miércoles a las 18:30 horas, alineado al benchmark internacional que identifica martes y miércoles como días óptimos para webinars del sector financiero (Goldcast, 2025), y al patrón post-laboral del público chileno de finanzas personales."),

      p("El lead magnet pre-webinar es un PDF descargable de 10 páginas titulado \"Guía 2026: Cómo empezar a invertir desde $100.000 en Chile — Tokens vs Inversión Directa explicado simple\". Cumple tres funciones: (1) bajar la barrera de entrada antes de comprometer la asistencia a un evento sincrónico, (2) capturar datos básicos (nombre, email, teléfono) más una pre-segmentación de perfil (Token / Directa / Exploración), y (3) calentar la promesa central del webinar entregando valor educativo previo."),

      p("La identidad visual del webinar y del lead magnet mantiene coherencia estricta con la paleta corporativa de Cumplo: azul institucional (#1F3864), verde acción (#1D9E75) y amarillo highlight (#F0A500), con tipografía Arial para legibilidad cross-device. La portada del PDF y los slides del webinar reutilizan elementos visuales de la plataforma para reforzar reconocimiento."),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════ 3. GUION Y ESTRUCTURA NARRATIVA ═══════
      h1("3. Guion y estructura narrativa del webinar"),

      p("La estructura narrativa se organiza en seis bloques cronometrados que siguen un arco problema → educación → solución → demostración → prueba → activación. El tono comunicativo es profesional cercano, sin tecnicismos innecesarios, con un anclaje constante en ejemplos concretos del mercado chileno."),

      // Tabla de bloques
      new Table({
        width: { size: TBL_W, type: WidthType.DXA },
        columnWidths: [1200, 2200, 4226, 1400],
        rows: [
          new TableRow({ children: [
            headerCell("Minutos", 1200, { center: true }),
            headerCell("Bloque", 2200),
            headerCell("Contenido y recursos clave", 4226),
            headerCell("Métrica de retención", 1400, { center: true }),
          ]}),
          new TableRow({ children: [
            dataCell("0–3", 1200, { center: true }),
            dataCell([ts("Bienvenida + Hook", { b: true, c: COLORS.h1 })], 2200),
            dataCell("Apertura con pregunta directa en chat (\"¿cuánta plata tienen parada en cuenta corriente?\"). Anclaje al promedio de 4,2 meses que tardan los inversores nuevos. Slide negro de apertura.", 4226, { justify: true }),
            badgeCell("100% base", 1400, COLORS.cumpleBg, COLORS.cumpleTx),
          ]}),
          new TableRow({ children: [
            dataCell("3–10", 1200, { center: true, fill: COLORS.tblRowAlt }),
            dataCell([ts("Problema", { b: true, c: COLORS.h1 })], 2200, { fill: COLORS.tblRowAlt }),
            dataCell("Plata parada en cuenta de ahorro: inflación 4,5% vs DAP 0,3%. Gráfico comparativo. Las tres fricciones más frecuentes (empezar, riesgo, liquidez).", 4226, { justify: true, fill: COLORS.tblRowAlt }),
            badgeCell("≈92% retención", 1400, COLORS.cumpleBg, COLORS.cumpleTx),
          ]}),
          new TableRow({ children: [
            dataCell("10–22", 1200, { center: true }),
            dataCell([ts("Solución (Tokens vs Directa)", { b: true, c: COLORS.h1 })], 2200),
            dataCell("Diferenciación con analogía \"menú ejecutivo vs carta\". Detalles Index Token (7,38% acum, liquidez diaria post-mes 1) y Puma Token (8,41% acum, trimestral). Inversión Directa: tasas 12,5%-21%, plazos 15-186 días. Árbol de decisión visual.", 4226, { justify: true }),
            badgeCell("≈80% retención", 1400, COLORS.cumpleBg, COLORS.cumpleTx),
          ]}),
          new TableRow({ children: [
            dataCell("22–32", 1200, { center: true, fill: COLORS.tblRowAlt }),
            dataCell([ts("Demo plataforma", { b: true, c: COLORS.h1 })], 2200, { fill: COLORS.tblRowAlt }),
            dataCell("Pantalla en vivo Cumplo. Flujo completo de compra Index Token y de selección de oportunidad Directa. Backup grabado en caso de fallas.", 4226, { justify: true, fill: COLORS.tblRowAlt }),
            badgeCell("Peak engagement", 1400, COLORS.starBg, COLORS.starTx),
          ]}),
          new TableRow({ children: [
            dataCell("32–40", 1200, { center: true }),
            dataCell([ts("Casos + objeciones", { b: true, c: COLORS.h1 })], 2200),
            dataCell("Caso conservador ($500K en Index Token, liquidez post-mes 1) + caso activo (10 min/semana en Cumplo One). Tres objeciones top respondidas: impago, liquidez urgente, suficiencia del ticket mínimo.", 4226, { justify: true }),
            badgeCell("≈65% retención", 1400, COLORS.starBg, COLORS.starTx),
          ]}),
          new TableRow({ children: [
            dataCell("40–60", 1200, { center: true, fill: COLORS.tblRowAlt }),
            dataCell([ts("CTA + Q&A 15 min", { b: true, c: COLORS.h1 })], 2200, { fill: COLORS.tblRowAlt }),
            dataCell("Cierre directo: \"si salen sin hacer nada, en 48h se difumina el 80%\". CTA \"esta semana, primera operación desde $100.000\". Slide con QR + URL. Q&A abierto con contador visual.", 4226, { justify: true, fill: COLORS.tblRowAlt }),
            badgeCell("≈53% retención", 1400, COLORS.starBg, COLORS.starTx),
          ]}),
        ],
      }),

      spacer(120),

      p("El llamado a la acción final es deliberadamente accionable y suave: en lugar de prometer rentabilidades, invita a \"hacer la primera operación desde $100.000 esta semana\" reforzando que el objetivo no es maximizar retorno sino conocer la plataforma. Esta calibración responde a la regulación de comunicaciones financieras y al insight conductual de que la primera barrera no es voluntad sino fricción cognitiva."),

      // ═══════ 4. PLAN DE DIFUSIÓN Y SEGMENTACIÓN ═══════
      h1("4. Plan de difusión y segmentación de audiencia"),

      p("La estrategia de difusión combina canales pagados (Meta Ads, LinkedIn Ads) y orgánicos (LinkedIn, Instagram Stories, base de datos propia EP1) sobre una ventana de 14 días pre-webinar y 14 días post. La selección responde al perfil de cada persona: Meta cubre a Camila y Matías en feed y stories; LinkedIn focaliza a Roberto y a profesionales de gestión financiera. WhatsApp ManyChat reactiva la base de 697 leads de EP1 que ya interactuaron conversacionalmente."),

      // Tabla cronograma resumido
      new Table({
        width: { size: TBL_W, type: WidthType.DXA },
        columnWidths: [1200, 2400, 5426],
        rows: [
          new TableRow({ children: [
            headerCell("Día", 1200, { center: true }),
            headerCell("Canal + acción", 2400),
            headerCell("Audiencia", 5426),
          ]}),
          ...([
            ["D-14", "Meta Ads + Email blast", "Lookalike Camila/Matías (Meta) + 412 base EP1 (registrados + latentes)"],
            ["D-10", "LinkedIn orgánico + IG Stories", "Top funnel profesional + retargeting Meta cookie pool"],
            ["D-7", "Email recordatorio + Meta ads opt.", "Inscritos al webinar + top funnel"],
            ["D-5", "WhatsApp ManyChat blast", "697 leads EP1 que iniciaron conversación"],
            ["D-2", "Email \"temario detallado\"", "Inscritos confirmados"],
            ["D-0 (1h antes)", "Email + WhatsApp \"empezamos\"", "Inscritos · evento detonante de asistencia"],
            ["D+1", "Email replay (versión A asistentes / B no-asistentes)", "Inscritos totales 1.580"],
            ["D+3", "Email \"5 takeaways + PDF\"", "Audiencia que vio replay + asistentes"],
            ["D+7", "Email CTA \"¿listo para invertir?\"", "Audiencia engaged · KPI ⭐ activación"],
            ["D+14", "Meta retargeting + último email", "Asistentes que no invirtieron · recuperación"],
          ].map((r, i) => new TableRow({ children: [
            dataCell(r[0], 1200, { center: true, bold: true, color: COLORS.h1, fill: i % 2 === 0 ? COLORS.tblRow : COLORS.tblRowAlt }),
            dataCell(r[1], 2400, { fill: i % 2 === 0 ? COLORS.tblRow : COLORS.tblRowAlt }),
            dataCell(r[2], 5426, { fill: i % 2 === 0 ? COLORS.tblRow : COLORS.tblRowAlt, justify: true }),
          ]}))),
        ],
      }),

      spacer(120),

      p("La segmentación dentro de HubSpot crea seis listas dinámicas: descargadores del lead magnet sin inscripción, inscritos pre-webinar, asistentes en vivo con engagement alto (≥75% del tiempo), asistentes parciales, no-asistentes inscritos, y conversores post-webinar. Cada lista recibe una secuencia de comunicaciones diferenciada que respeta el grado de interés revelado por la conducta del lead."),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════ 5. INFORME ANALÍTICO ═══════
      h1("5. Informe analítico personalizado y modelo de atribución"),

      p("El informe analítico se materializa en un dashboard interactivo de siete secciones (KPI top, embudo, atribución, cohortes, engagement, email sequence, hallazgos), construido con Chart.js y simulando datos coherentes con la realidad de Cumplo. Las métricas se organizan por etapa del journey: captación (CTR, CPL al lead magnet), activación (tasa de inscripción al webinar, asistencia), engagement (retención minuto a minuto), y conversión (primera inversión en 30 días, capital movilizado, ROAS)."),

      h2("5.1 Modelo de atribución elegido: W-shaped (30-30-30-10)"),

      p("Se descartan los modelos uni-touch (first-click, last-click) porque invisibilizan la contribución del webinar al pipeline. Last-click sobre-atribuye al email D+7 (cierre); first-click sobre-atribuye al ad inicial. El modelo lineal diluye el peso del webinar al mismo nivel que touches triviales como una apertura de email. El modelo U-shaped (40-20-40) reconoce los extremos del journey pero asigna solo 20% al tramo intermedio, donde reside el webinar."),

      p([
        t("Se elige el modelo "),
        t("W-shaped (30-30-30-10)", { b: true }),
        t(" porque reconoce tres hitos críticos en el journey de Cumplo: (1) primer contacto (anuncio captador, 30%), (2) creación de lead (inscripción al webinar, 30%) y (3) creación de oportunidad (asistencia efectiva al webinar, 30%). El 10% restante se distribuye en touches de nutrición. Este modelo está nativamente implementado en HubSpot Marketing Hub. Caso documentado (Heeet, 2026): bajo W-shaped, los webinars obtienen 34% del crédito del pipeline; bajo last-click, menos del 5%."),
      ]),

      // Tabla de KPIs clave simulados
      h2("5.2 KPIs principales simulados (resultados del piloto webinar)"),

      new Table({
        width: { size: TBL_W, type: WidthType.DXA },
        columnWidths: [3000, 1600, 1800, 1400, 1226],
        rows: [
          new TableRow({ children: [
            headerCell("Indicador", 3000),
            headerCell("Tipo", 1600, { center: true }),
            headerCell("Meta", 1800, { center: true }),
            headerCell("Resultado", 1400, { center: true }),
            headerCell("Estado", 1226, { center: true }),
          ]}),
          ...[
            ["CTR de ads (Meta+LinkedIn)", "Captación", "≥1,5%", "2,02%", "Cumple", COLORS.cumpleBg, COLORS.cumpleTx],
            ["CPL al lead magnet (PDF)", "Captación", "≤$1.500", "$1.194", "Cumple", COLORS.cumpleBg, COLORS.cumpleTx],
            ["Inscripciones totales al webinar", "Activación", "≥1.200", "1.580", "Cumple", COLORS.cumpleBg, COLORS.cumpleTx],
            ["Tasa de asistencia en vivo", "Activación", "≥35%", "40,0%", "Cumple", COLORS.cumpleBg, COLORS.cumpleTx],
            ["Retención promedio webinar (≥30 min)", "Engagement", "≥45%", "52,4%", "Cumple", COLORS.cumpleBg, COLORS.cumpleTx],
            ["Primeras inversiones atribuidas ⭐", "Conversión", "≥150", "236", "Cumple", COLORS.starBg, COLORS.starTx],
            ["Capital movilizado atribuido ⭐", "Conversión", "≥$30M CLP", "$67,2M CLP", "Cumple", COLORS.starBg, COLORS.starTx],
            ["ROAS sobre capital movilizado", "Conversión", "≥10x", "17,7x", "Cumple", COLORS.starBg, COLORS.starTx],
            ["Recuperación de latentes EV1 (171)", "Recuperación", "≥25%", "10,5%", "No cumple", COLORS.riskBg, COLORS.riskTx],
          ].map((r, i) => new TableRow({ children: [
            dataCell([ts(r[0], { b: true, c: COLORS.h1 })], 3000, { fill: i % 2 === 0 ? COLORS.tblRow : COLORS.tblRowAlt }),
            dataCell(r[1], 1600, { center: true, fill: i % 2 === 0 ? COLORS.tblRow : COLORS.tblRowAlt }),
            dataCell(r[2], 1800, { center: true, fill: i % 2 === 0 ? COLORS.tblRow : COLORS.tblRowAlt }),
            dataCell([ts(r[3], { b: true, c: COLORS.h1 })], 1400, { center: true, fill: i % 2 === 0 ? COLORS.tblRow : COLORS.tblRowAlt }),
            badgeCell(r[4], 1226, r[5], r[6]),
          ]})),
        ],
      }),

      spacer(120),

      p("El análisis por cohortes valida causalmente el rol del webinar: los asistentes en vivo con engagement alto (≥30 min) convierten al 32,0%, vs 3,9% de los inscritos no-asistentes y 1,2% de los descargadores de lead magnet que no se inscribieron al webinar. El lift entre el cohort más alto y el baseline es 26x, lo que confirma que el webinar opera como evento bisagra del journey, no como mero touchpoint adicional."),

      // ═══════ 6. INTERPRETACIÓN Y CONCLUSIONES ═══════
      h1("6. Interpretación y conclusiones"),

      p("Los resultados simulados validan la hipótesis estratégica central: un webinar bien diseñado, combinado con un lead magnet pre-evento y una secuencia de email diferenciada por conducta, es capaz de movilizar el segmento mid-funnel con multiplicadores significativamente superiores a los obtenidos por la sola activación conversacional de la EP1. El ROAS sobre capital movilizado se multiplica por 2,3x respecto al baseline EP1 (de 7,7x a 17,7x) y el número absoluto de primeras inversiones efectivas crece 3,4x (de 70 a 236)."),

      h2("6.1 Hallazgos clave"),

      bullet([t("El webinar funciona como evento bisagra. Quienes lo ven en vivo y permanecen ≥30 minutos convierten a 32%, vs 3,9% de los inscritos que no asisten. La causalidad se sostiene en la magnitud del lift (8x)."), ]),
      bullet([t("La persona Camila lidera el embudo top. Mayor CTR (2,20%) y menor CPL ($926), lo que justifica reasignar 60% del presupuesto LinkedIn a lookalikes Meta de este perfil."), ]),
      bullet([t("El email D-0 \"una hora antes\" es el touchpoint con mayor tasa de apertura (71%) y CTR (41%). Confirma que la fricción de asistencia no es interés, sino recordatorio activo en el momento correcto."), ]),
      bullet([t("Los latentes EP1 quedaron bajo expectativa (10,5% vs 25% meta). Hipótesis: el ángulo \"primera inversión\" no calza con quienes ya superaron esa duda y están detenidos por una segunda barrera (operaciones premium, dudas avanzadas). Próxima edición debe segmentarlos con ángulo diferente."), ]),

      h2("6.2 Propuestas de mejora para la siguiente edición"),

      bullet([t("Crear una segunda edición de webinar específica para latentes EP1 con tema \"de registrado a inversor: cómo elegir tu primera operación\" centrada en demo profunda y casos avanzados."), ]),
      bullet([t("Optimizar el bloque \"riesgo y default\" del webinar (minuto 40-44), donde se observa un drop-off de 9 puntos. Sugerencia: visualización interactiva de la curva histórica de recuperación."), ]),
      bullet([t("Agregar un SMS recordatorio 15 minutos antes del webinar para complementar el email D-0. Hipótesis: +6 puntos en tasa de asistencia."), ]),
      bullet([t("Reasignar presupuesto: 60% del gasto LinkedIn → Meta lookalikes Camila. CPL esperado: -18%."), ]),

      p("La estrategia propuesta es coherente con la naturaleza del producto financiero ofrecido por Cumplo, con el comportamiento documentado del público objetivo y con los benchmarks del sector. El webinar como lead magnet se posiciona como instrumento inbound de mid-funnel especialmente potente para activar leads con intención latente, y su impacto se vuelve medible y defendible cuando se acompaña de un modelo de atribución multi-touch como el W-shaped, capaz de visibilizar el aporte real del evento al pipeline comercial."),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════ REFERENCIAS ═══════
      h1("Referencias"),

      new Paragraph({
        spacing: { before: 80, after: 80, line: LINE_1_5 },
        alignment: AlignmentType.JUSTIFIED,
        indent: { left: 360, hanging: 360 },
        children: [
          t("Cumplo. (2025). "),
          t("Financiamiento colaborativo: inversión con sentido", { i: true }),
          t(". "),
          new ExternalHyperlink({ children: [t("https://cumplo.com/", { c: "0563C1", u: true })], link: "https://cumplo.com/" }),
        ],
      }),
      new Paragraph({
        spacing: { before: 80, after: 80, line: LINE_1_5 },
        alignment: AlignmentType.JUSTIFIED,
        indent: { left: 360, hanging: 360 },
        children: [
          t("Goldcast. (2025). "),
          t("2025 B2B Webinar Benchmark Report", { i: true }),
          t(". "),
          new ExternalHyperlink({ children: [t("https://www.goldcast.io/reports/b2b-webinar-benchmark-report-2025", { c: "0563C1", u: true })], link: "https://www.goldcast.io/reports/b2b-webinar-benchmark-report-2025" }),
        ],
      }),
      new Paragraph({
        spacing: { before: 80, after: 80, line: LINE_1_5 },
        alignment: AlignmentType.JUSTIFIED,
        indent: { left: 360, hanging: 360 },
        children: [
          t("HubSpot. (2025). "),
          t("Multi-Touch Revenue Attribution", { i: true }),
          t(". "),
          new ExternalHyperlink({ children: [t("https://blog.hubspot.com/marketing/multi-touch-attribution", { c: "0563C1", u: true })], link: "https://blog.hubspot.com/marketing/multi-touch-attribution" }),
        ],
      }),
      new Paragraph({
        spacing: { before: 80, after: 80, line: LINE_1_5 },
        alignment: AlignmentType.JUSTIFIED,
        indent: { left: 360, hanging: 360 },
        children: [
          t("Heeet. (2026, enero). "),
          t("W-Shaped Attribution: The B2B Pipeline Model That Gives Marketers Visibility Across the Funnel", { i: true }),
          t(". "),
          new ExternalHyperlink({ children: [t("https://www.heeet.io/blog/w-shaped-attribution", { c: "0563C1", u: true })], link: "https://www.heeet.io/blog/w-shaped-attribution-the-pipeline-model-that-gives-b2b-marketers-visibility-across-the-funnel" }),
        ],
      }),
      new Paragraph({
        spacing: { before: 80, after: 80, line: LINE_1_5 },
        alignment: AlignmentType.JUSTIFIED,
        indent: { left: 360, hanging: 360 },
        children: [
          t("ON24. (2025). "),
          t("2025 Digital Experience Benchmarks: Financial Services", { i: true }),
          t(". "),
          new ExternalHyperlink({ children: [t("https://www.on24.com/blog/key-takeaways-2025-digital-experience-benchmarks-financial-services/", { c: "0563C1", u: true })], link: "https://www.on24.com/blog/key-takeaways-from-the-2025-digital-experience-benchmarks-for-financial-services/" }),
        ],
      }),
      new Paragraph({
        spacing: { before: 80, after: 80, line: LINE_1_5 },
        alignment: AlignmentType.JUSTIFIED,
        indent: { left: 360, hanging: 360 },
        children: [
          t("DemandSage. (2025). "),
          t("Webinar Statistics 2026: Trends and Benchmarks", { i: true }),
          t(". "),
          new ExternalHyperlink({ children: [t("https://www.demandsage.com/webinar-statistics/", { c: "0563C1", u: true })], link: "https://www.demandsage.com/webinar-statistics/" }),
        ],
      }),

      spacer(200),

      // ═══════ DECLARACIÓN IA ═══════
      h2("Declaración de uso de Inteligencia Artificial"),

      p("El contenido de este trabajo fue desarrollado con apoyo de herramientas de Inteligencia Artificial (Claude Code de Anthropic, asistentes generativos para redacción, análisis de datos y simulación de visualizaciones) bajo supervisión académica y cumpliendo con los criterios éticos de integridad y autoría establecidos por DuocUC. Todos los datos numéricos del piloto webinar son simulaciones académicas; los datos sobre Cumplo provienen de fuentes públicas verificables.", { noIndent: true }),

    ],
  }],
});

// ═══════ GENERAR ARCHIVO ═══════
Packer.toBuffer(doc).then(buffer => {
  const path = "Informe_EV2_Webinar_Cumplo.docx";
  fs.writeFileSync(path, buffer);
  console.log(`OK Generado: ${path} (${(buffer.length / 1024).toFixed(1)} KB)`);
});
