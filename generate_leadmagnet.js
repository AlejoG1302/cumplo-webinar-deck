// =============================================================================
// LEAD MAGNET PDF — "Guía 2026: Cómo empezar a invertir desde $100.000 en Chile"
// 10 páginas · identidad visual Cumplo · CTA al webinar
// =============================================================================
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Footer, AlignmentType, BorderStyle, WidthType, ShadingType,
  VerticalAlign, PageNumber, PageBreak, ExternalHyperlink,
} = require("docx");

const COLORS = {
  primary: "1F3864", secondary: "2E5090",
  accent: "1D9E75", amber: "BA7517", warning: "F0A500",
  body: "333333", muted: "666666", light: "AAAAAA",
  white: "FFFFFF",
  bgLight: "F4F6FB", bgAccent: "E6F8F2", bgAmber: "FFF8E8", bgRisk: "FCEBEB",
};
const FONT = "Arial";
const SZ = { body: 24, sm: 20, xs: 18, h1: 36, h2: 28, h3: 26, title: 56, hero: 44 };
const TBL_W = 9026;
const LINE_1_4 = 336;

const BORDER_NONE = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const NO_BORDERS = { top: BORDER_NONE, bottom: BORDER_NONE, left: BORDER_NONE, right: BORDER_NONE };
const BORDER_LIGHT = { style: BorderStyle.SINGLE, size: 1, color: "DDDDDD" };
const LIGHT_BORDERS = { top: BORDER_LIGHT, bottom: BORDER_LIGHT, left: BORDER_LIGHT, right: BORDER_LIGHT };

function t(text, opts = {}) {
  return new TextRun({
    text, font: FONT,
    size: opts.sz || SZ.body,
    bold: opts.b, italics: opts.i, color: opts.c,
    underline: opts.u ? {} : undefined, break: opts.br,
  });
}
function ts(text, opts = {}) { return t(text, { ...opts, sz: SZ.sm }); }

function p(runs, opts = {}) {
  return new Paragraph({
    spacing: { before: 100, after: 100, line: LINE_1_4 },
    alignment: opts.align || AlignmentType.JUSTIFIED,
    children: Array.isArray(runs) ? runs : [t(runs)],
  });
}
function h1(text) {
  return new Paragraph({
    spacing: { before: 200, after: 100, line: LINE_1_4 },
    children: [t(text, { b: true, c: COLORS.primary, sz: SZ.h1 })],
  });
}
function h2(text) {
  return new Paragraph({
    spacing: { before: 160, after: 80, line: LINE_1_4 },
    children: [t(text, { b: true, c: COLORS.secondary, sz: SZ.h2 })],
  });
}
function bullet(text) {
  return new Paragraph({
    spacing: { before: 60, after: 60, line: LINE_1_4 },
    indent: { left: 400, hanging: 240 },
    children: [t("•  ", { b: true, c: COLORS.accent }), ...(Array.isArray(text) ? text : [t(text)])],
  });
}
function spacer(before = 100) { return new Paragraph({ spacing: { before }, children: [] }); }

// Caja destacada (callout)
function callout(title, body, bgColor, txColor) {
  return new Table({
    width: { size: TBL_W, type: WidthType.DXA },
    columnWidths: [TBL_W],
    rows: [new TableRow({
      children: [new TableCell({
        width: { size: TBL_W, type: WidthType.DXA },
        shading: { fill: bgColor, type: ShadingType.CLEAR },
        borders: { top: { style: BorderStyle.SINGLE, size: 8, color: txColor },
                   bottom: BORDER_NONE, left: BORDER_NONE, right: BORDER_NONE },
        margins: { top: 200, bottom: 200, left: 200, right: 200 },
        children: [
          new Paragraph({ spacing: { after: 100 }, children: [t(title, { b: true, c: txColor, sz: SZ.h3 })] }),
          new Paragraph({ alignment: AlignmentType.JUSTIFIED, children: [t(body, { c: COLORS.body })] }),
        ],
      })],
    })],
  });
}

// Producto card (Token / Directa)
function productCard(title, color, bgColor, items) {
  const itemParagraphs = items.map(item => new Paragraph({
    spacing: { before: 60, after: 60 },
    children: [t("•  ", { c: color, b: true }), ts(item[0], { b: true, c: COLORS.body }), ts(": " + item[1], { c: COLORS.body })],
  }));
  return new Table({
    width: { size: TBL_W, type: WidthType.DXA },
    columnWidths: [TBL_W],
    rows: [new TableRow({
      children: [new TableCell({
        width: { size: TBL_W, type: WidthType.DXA },
        shading: { fill: bgColor, type: ShadingType.CLEAR },
        borders: { top: { style: BorderStyle.SINGLE, size: 12, color },
                   bottom: BORDER_LIGHT, left: BORDER_LIGHT, right: BORDER_LIGHT },
        margins: { top: 200, bottom: 200, left: 240, right: 240 },
        children: [
          new Paragraph({ spacing: { after: 120 }, children: [t(title, { b: true, c: color, sz: SZ.h3 })] }),
          ...itemParagraphs,
        ],
      })],
    })],
  });
}

const doc = new Document({
  styles: { default: { document: { run: { font: FONT, size: SZ.body } } } },
  sections: [{
    properties: {
      page: {
        size: { width: 11906, height: 16838 },
        margin: { top: 1200, right: 1200, bottom: 1200, left: 1200 },
      },
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            t("Guía 2026 Cumplo · Cómo empezar a invertir desde $100.000 · Pág. ", { c: COLORS.light, sz: SZ.xs }),
            new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: SZ.xs, color: COLORS.light }),
          ],
        })],
      }),
    },
    children: [

      // ═══════ PORTADA ═══════
      new Paragraph({
        spacing: { before: 1800, after: 200 }, alignment: AlignmentType.CENTER,
        children: [t("CUMPLO", { b: true, c: COLORS.primary, sz: SZ.body * 1.4 })],
      }),
      new Paragraph({
        spacing: { before: 100, after: 800 }, alignment: AlignmentType.CENTER,
        children: [t("Guía 2026", { c: COLORS.amber, sz: SZ.h2 })],
      }),
      new Paragraph({
        spacing: { before: 200, after: 200 }, alignment: AlignmentType.CENTER,
        children: [t("Cómo empezar a invertir", { b: true, c: COLORS.primary, sz: SZ.hero })],
      }),
      new Paragraph({
        spacing: { before: 100, after: 200 }, alignment: AlignmentType.CENTER,
        children: [t("desde $100.000 en Chile", { b: true, c: COLORS.accent, sz: SZ.hero })],
      }),
      new Paragraph({
        spacing: { before: 400, after: 400 }, alignment: AlignmentType.CENTER,
        children: [t("Tokens vs Inversión Directa explicado simple", { i: true, c: COLORS.muted, sz: SZ.h3 })],
      }),
      spacer(600),
      new Paragraph({
        spacing: { before: 800, after: 100 }, alignment: AlignmentType.CENTER,
        children: [t("Para inversores que parten desde cero", { c: COLORS.muted, sz: SZ.body })],
      }),
      new Paragraph({
        spacing: { before: 100, after: 100 }, alignment: AlignmentType.CENTER,
        children: [t("Sin jerga financiera · 10 páginas · 12 minutos de lectura", { c: COLORS.light, sz: SZ.sm })],
      }),
      new Paragraph({ children: [new PageBreak()] }),

      // ═══════ PÁGINA 2 — CAPÍTULO 1 ═══════
      h1("1. Por qué tu plata pierde valor en el banco"),

      p("Si tienes plata en una cuenta de ahorro hace más de 3 meses, este capítulo es para ti. La cuenta de ahorro típica en Chile paga entre 0,2% y 0,5% anual. La inflación promedio de los últimos 12 meses estuvo cerca del 4,5%. La matemática es directa: tu dinero pierde poder de compra cada año que no se mueve."),

      callout("El costo invisible",
        "Si tienes $1.000.000 parado en una cuenta de ahorro al 0,3% anual, al cabo de un año ese millón vale aproximadamente $955.000 en términos reales. No es que pierdas plata visible — es que la inflación se la come en silencio.",
        COLORS.bgRisk, COLORS.amber),

      spacer(100),

      p("La pregunta no es si tu plata debería trabajar más fuerte. La respuesta a eso ya la sabes. La pregunta real es cómo dar el primer paso sin perderte en el camino. Esta guía existe exactamente para eso: para que en 12 minutos sepas qué opciones tienes, cuál encaja con tu perfil, y cómo empezar."),

      h2("Lo que vas a aprender en esta guía"),

      bullet("Qué es el crowdlending y por qué se llama inversión colaborativa"),
      bullet("Cuál es la diferencia real entre Tokens e Inversión Directa"),
      bullet("Qué riesgos existen y cómo se gestionan en plataformas reguladas"),
      bullet("Cómo se ve un inversor que ya pasó por este camino"),
      bullet("Qué pasos concretos puedes dar esta semana"),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════ PÁGINA 3 — CAPÍTULO 2 ═══════
      h1("2. Qué es el crowdlending"),

      p("Crowdlending es un nombre formal para una idea simple: un grupo de personas presta dinero a empresas que necesitan financiamiento. A diferencia de un banco, donde una sola institución concentra el préstamo, en crowdlending el riesgo y la ganancia se distribuyen entre muchos inversores."),

      p("En Chile, Cumplo es la plataforma de crowdlending con mayor trayectoria. Desde 2012 ha permitido el financiamiento de USD 3.300 millones a más de 7.200 pymes, con una tasa histórica de default del 0,45% (Cumplo, 2025). Es decir, de cada 100 operaciones, menos de 1 no se paga."),

      callout("¿Cómo funciona en concreto?",
        "Una pyme necesita capital de trabajo. En lugar de pedirle a un banco, publica su necesidad en Cumplo. Los inversores leen los detalles (rubro, plazo, tasa, historial) y deciden si participan. Cuando se llena el cupo, la pyme recibe el dinero. Cumple con el pago en el plazo acordado, y los inversores reciben capital + intereses.",
        COLORS.bgLight, COLORS.primary),

      spacer(120),

      p("Esto no es nuevo. El modelo existe en Europa hace más de 15 años. Lo que cambió en los últimos años es la madurez de las plataformas, la regulación (en Chile, la Ley Fintec) y la facilidad tecnológica para participar desde el celular. Hoy puedes invertir desde poco más de $100.000 sin tener que ser un experto financiero."),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════ PÁGINA 4 — CAPÍTULO 3: TOKENS ═══════
      h1("3. Tokens explicados simple"),

      p("Los Tokens son la opción más simple para empezar. Compras tokens, y la plataforma distribuye tu dinero automáticamente en múltiples financiamientos de pymes. No tienes que elegir a qué empresa le prestas: el sistema lo hace por ti, manteniendo un portafolio diversificado."),

      p("Cumplo ofrece dos tipos de Tokens, diseñados para perfiles distintos:"),

      spacer(80),

      productCard("Index Token", COLORS.accent, COLORS.bgAccent, [
        ["Rentabilidad acumulada", "7,38% (referencia histórica del portafolio)"],
        ["Liquidez", "Diaria después del primer mes"],
        ["Diversificación", "Automática en múltiples pymes"],
        ["Perfil ideal", "Quien valora flexibilidad sobre rentabilidad"],
        ["Ticket de entrada", "Desde aproximadamente $100.000 CLP"],
      ]),

      spacer(120),

      productCard("Puma Token", COLORS.amber, COLORS.bgAmber, [
        ["Rentabilidad acumulada", "8,41% (referencia histórica del portafolio)"],
        ["Liquidez", "Trimestral"],
        ["Diversificación", "Automática, con énfasis en rentabilidad"],
        ["Perfil ideal", "Quien puede planificar liquidez con anticipación"],
        ["Ticket de entrada", "Desde aproximadamente $100.000 CLP"],
      ]),

      spacer(120),

      p("Si tuviéramos que resumirlo en una sola frase: los Tokens son para personas que prefieren automatizar y olvidarse. Ideal para una primera inversión que no requiere atención semanal."),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════ PÁGINA 5 — CAPÍTULO 4: DIRECTA ═══════
      h1("4. Inversión Directa explicada simple"),

      p("La Inversión Directa, que en Cumplo se llama Cumplo One, es la opción para quien prefiere elegir activamente. En vez de comprar un token y delegar la decisión, tú eliges en qué empresa específica invertir, por cuánto tiempo y cuánto dinero. Es como pasar del menú ejecutivo a la carta completa."),

      productCard("Cumplo One (Inversión Directa)", COLORS.primary, COLORS.bgLight, [
        ["Tasas brutas anuales históricas", "Entre 12,5% y 21% (referencia)"],
        ["Plazos", "De 15 a 186 días según operación"],
        ["Liquidez", "Al vencimiento de la operación elegida"],
        ["Control", "Tú eliges qué empresas, qué plazos, qué monto por operación"],
        ["Tiempo recomendado", "10-15 minutos semanales para revisar oportunidades"],
        ["Perfil ideal", "Quien quiere control activo y mayor potencial de retorno"],
      ]),

      spacer(140),

      h2("La analogía que mejor funciona"),

      p("Imagina que vas a un restaurante. Los Tokens son el menú ejecutivo — eliges nivel de precio, el chef decide los platos, te relajas y disfrutas lo que llega. Inversión Directa es la carta completa — pides exactamente lo que quieres, pero tienes que leer cada plato. Ninguna es incorrecta. Las dos generan rentabilidades históricamente superiores a una cuenta de ahorro bancaria."),

      callout("Regla de oro",
        "La pregunta no es cuál es mejor. Es cuál encaja con tu perfil y con cuánto tiempo quieres dedicarle. Muchos inversores empiezan con Tokens para conocer la plataforma, y luego escalan a una combinación de Tokens + Inversión Directa cuando ganan confianza.",
        COLORS.bgAccent, COLORS.accent),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════ PÁGINA 6 — CAPÍTULO 5: RIESGO ═══════
      h1("5. Riesgo: lo que nadie te cuenta"),

      p("Toda inversión tiene riesgo. Una guía honesta no te va a esconder esto. Lo importante no es eliminar el riesgo — eso es imposible — sino entenderlo, dimensionarlo y gestionarlo. Cumplo, como plataforma regulada, comunica abiertamente sus números."),

      h2("Los tres riesgos reales (y cómo se gestionan)"),

      callout("1. Riesgo de impago (default)",
        "La tasa histórica de default acumulado de Cumplo es 0,45%. Esto significa que de cada 1.000 operaciones, menos de 5 no llegan a completarse. Cumplo cuenta con un equipo de cobranza que gestiona cada caso, con una tasa de recuperación histórica del 99,55%. La forma de mitigar este riesgo es diversificar entre múltiples operaciones o usar Tokens.",
        COLORS.bgRisk, COLORS.amber),

      spacer(120),

      callout("2. Riesgo de liquidez",
        "Index Token tiene liquidez diaria después del primer mes. Puma Token, trimestral. Inversión Directa, al vencimiento de la operación. La regla de oro: invierte solo plata que no necesites dentro del plazo elegido.",
        COLORS.bgAmber, COLORS.amber),

      spacer(120),

      callout("3. Riesgo de plataforma",
        "Cumplo es una Empresa B, regulada bajo la Ley Fintec en Chile. Opera desde 2012 y ha financiado USD 3.300 millones. Esto no elimina el riesgo, pero lo acota significativamente respecto a plataformas nuevas sin trayectoria.",
        COLORS.bgLight, COLORS.primary),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════ PÁGINA 7 — CAPÍTULO 6: CASO REAL ═══════
      h1("6. Cómo se ve un inversor real"),

      p("Los casos que siguen son representativos del comportamiento típico de inversores que pasaron por este camino. Los nombres y montos están anonimizados; los productos y plazos son reales."),

      h2("Caso 1 · Perfil conservador"),

      callout("Camila, 32 años, Santiago",
        "Llegó a Cumplo con $500.000 ahorrados hace dos años en una cuenta de ahorro. Eligió Index Token por la liquidez diaria post-mes 1 y la diversificación automática. En 12 meses acumuló rentabilidades consistentes con el desempeño histórico del portafolio. No tuvo que hacer nada después de la primera compra — el sistema lo manejó. Cuando necesitó parte de la plata para un viaje, la sacó en 24 horas.",
        COLORS.bgAccent, COLORS.accent),

      spacer(140),

      h2("Caso 2 · Perfil activo"),

      callout("Matías, 38 años, Concepción",
        "Quería más control. Eligió Inversión Directa y dedicó un promedio de 10 minutos semanales a revisar oportunidades. Invirtió en financiamientos de pymes con plazos de 30 a 90 días, armando un portafolio diversificado en distintas empresas y rubros. La clave para él fue no concentrar — distribuir entre operaciones de distinto tipo. Las tasas brutas anuales de sus operaciones estuvieron en el rango histórico de la plataforma.",
        COLORS.bgAmber, COLORS.amber),

      spacer(140),

      p("Lo interesante de comparar estos dos casos: ambos están \"haciendo lo correcto\" para su perfil. Camila no necesita más complejidad. Matías necesita más control. Ninguno habría sido feliz con el camino del otro."),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════ PÁGINA 8 — CAPÍTULO 7: PRÓXIMO PASO ═══════
      h1("7. Tu próximo paso"),

      p("Si llegaste hasta acá, ya sabes lo esencial. Ahora viene la parte que la mayoría posterga: pasar de información a acción. Una estadística incómoda: el inversor promedio que se registra en Cumplo tarda 4,2 meses entre el registro y su primera operación. Esos cuatro meses son meses de inflación trabajando en contra."),

      h2("Tres pasos concretos esta semana"),

      bullet([t("1. ", { b: true, c: COLORS.primary }), t("Definí tu perfil.", { b: true }), t(" Releé los capítulos 3 y 4 y decidí: ¿Token o Inversión Directa? Si dudás, empezá por Token.")]),
      bullet([t("2. ", { b: true, c: COLORS.primary }), t("Definí tu monto inicial.", { b: true }), t(" No tiene que ser un monto grande. $100.000 es suficiente para conocer el proceso. La primera inversión no es para maximizar retorno — es para perder el miedo.")]),
      bullet([t("3. ", { b: true, c: COLORS.primary }), t("Ejecutá.", { b: true }), t(" Entrá a invierte.cumplo.com, completá el registro si no lo hiciste aún, y hacé tu primera operación. El proceso completo toma menos de 15 minutos.")]),

      spacer(160),

      // CTA AL WEBINAR
      new Table({
        width: { size: TBL_W, type: WidthType.DXA },
        columnWidths: [TBL_W],
        rows: [new TableRow({ children: [new TableCell({
          width: { size: TBL_W, type: WidthType.DXA },
          shading: { fill: COLORS.primary, type: ShadingType.CLEAR },
          borders: NO_BORDERS,
          margins: { top: 300, bottom: 300, left: 300, right: 300 },
          children: [
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 },
              children: [t("¿Quieres ver esto en vivo y preguntar tus dudas?", { b: true, c: COLORS.white, sz: SZ.h2 })] }),
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 },
              children: [t("Webinar gratuito · 45 min + Q&A", { c: COLORS.warning, sz: SZ.h3 })] }),
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 100 },
              children: [t("Tu primera inversión en Cumplo: cómo elegir entre Tokens e Inversión Directa sin perderte", { i: true, c: COLORS.white, sz: SZ.body })] }),
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 200, after: 80 },
              children: [t("Reserva tu lugar →  invierte.cumplo.com/webinar", { b: true, c: COLORS.warning, sz: SZ.h3 })] }),
          ],
        })] })],
      }),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════ PÁGINA 9 — FAQs ═══════
      h1("8. Preguntas frecuentes"),

      h2("¿Cumplo es seguro?"),
      p("Cumplo opera bajo la Ley Fintec en Chile y es una Empresa B con más de 12 años de trayectoria. Toda inversión tiene riesgo, pero el riesgo de plataforma está acotado por la trayectoria, la regulación y la transparencia operacional. El default histórico acumulado es 0,45%."),

      h2("¿Cuánto necesito para empezar?"),
      p("Cumplo permite invertir desde poco más de $100.000 CLP. La recomendación práctica es empezar con un monto cómodo, no con todo lo que tengas ahorrado. La primera inversión es para conocer la plataforma, no para maximizar retorno."),

      h2("¿Y si necesito la plata de vuelta?"),
      p("Depende del producto. Index Token: liquidez diaria después del primer mes. Puma Token: liquidez trimestral. Inversión Directa: al vencimiento de la operación (plazos desde 15 días). Regla de oro: invierte solo plata que no necesites dentro del plazo que elegiste."),

      h2("¿Las rentabilidades están garantizadas?"),
      p("No. Las rentabilidades históricas son referencias del desempeño pasado, no promesas de desempeño futuro. Toda comunicación de Cumplo respeta este principio y la regulación vigente en Chile."),

      h2("¿Qué pasa con los impuestos?"),
      p("Las rentabilidades obtenidas a través de Cumplo están sujetas a la legislación tributaria chilena. La plataforma entrega la documentación necesaria para tu declaración anual. Para casos específicos, consulta con un contador o asesor tributario."),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════ PÁGINA 10 — GLOSARIO + SOBRE CUMPLO ═══════
      h1("9. Glosario rápido"),

      bullet([t("Crowdlending: ", { b: true, c: COLORS.primary }), t("préstamo colectivo. Un grupo de personas financia operaciones de empresas.")]),
      bullet([t("Default: ", { b: true, c: COLORS.primary }), t("incumplimiento de pago. Tasa histórica Cumplo: 0,45%.")]),
      bullet([t("Liquidez: ", { b: true, c: COLORS.primary }), t("velocidad con que puedes recuperar tu inversión.")]),
      bullet([t("Token: ", { b: true, c: COLORS.primary }), t("unidad de inversión que representa una porción del portafolio.")]),
      bullet([t("Diversificación: ", { b: true, c: COLORS.primary }), t("repartir el dinero entre múltiples operaciones para reducir riesgo concentrado.")]),
      bullet([t("Tasa bruta anual: ", { b: true, c: COLORS.primary }), t("rentabilidad antes de impuestos y comisiones, expresada en términos anuales.")]),

      h1("10. Sobre Cumplo"),

      p("Cumplo es la plataforma de financiamiento colaborativo con mayor trayectoria de América Latina. Opera en Chile, Perú, México y Estados Unidos. Es Empresa B, regulada bajo la Ley Fintec en Chile, y cuenta con más de USD 3.300 millones financiados desde 2012."),

      p("La misión de Cumplo es democratizar el acceso al financiamiento para pymes y abrir oportunidades de inversión transparentes para personas. Esta guía es parte del compromiso de educar a los inversores que parten desde cero."),

      spacer(200),

      // Final CTA
      new Paragraph({
        alignment: AlignmentType.CENTER, spacing: { before: 200, after: 100 },
        children: [t("Tu primera inversión empieza acá", { b: true, c: COLORS.primary, sz: SZ.h2 })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER, spacing: { before: 100, after: 100 },
        children: [
          t("invierte.cumplo.com  ·  ", { c: COLORS.accent, b: true, sz: SZ.h3 }),
          t("Webinar gratuito todos los miércoles", { c: COLORS.amber, sz: SZ.body }),
        ],
      }),
      spacer(140),
      new Paragraph({
        alignment: AlignmentType.CENTER, spacing: { before: 100, after: 100 },
        children: [t("Las rentabilidades históricas mencionadas son referencias. Invertir tiene riesgos. La presente guía es material educativo y no constituye recomendación financiera personalizada.", { i: true, c: COLORS.light, sz: SZ.xs })],
      }),

    ],
  }],
});

Packer.toBuffer(doc).then(buffer => {
  const path = "Lead_Magnet_Guia_2026_Cumplo.docx";
  fs.writeFileSync(path, buffer);
  console.log(`OK Lead Magnet generado: ${path} (${(buffer.length / 1024).toFixed(1)} KB)`);
});
