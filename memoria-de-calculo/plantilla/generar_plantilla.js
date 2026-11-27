// Genera la plantilla Word de la memoria de cálculo.
// Uso: node memoria-de-calculo/plantilla/generar_plantilla.js
// Salida: memoria-de-calculo/plantilla/memoria-de-calculo.docx
//
// Los colores, fuentes y medidas están en la sección ESTILO para que
// Codex o Claude puedan ajustarlos al estilo del usuario en un solo lugar.

const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, ShadingType, BorderStyle, AlignmentType, HeadingLevel,
  Header, Footer, PageNumber, TableOfContents, LevelFormat, PageBreak,
  VerticalAlign, TabStopType, TabStopPosition,
} = require("docx");

// ===================== ESTILO =====================
const FUENTE = "Arial";
const FUENTE_ECUACION = "Cambria Math";
const AZUL = "1F3864";        // color principal (títulos, encabezados de tabla)
const AZUL_CLARO = "D9E2F3";  // filas alternas / etiquetas
const GRIS = "595959";        // texto secundario
const VERDE = "E2EFDA";       // CUMPLE
const ROJO = "FBE2E2";        // NO CUMPLE
const ANCHO = 9360;           // ancho útil en DXA (carta con márgenes de 1")
// ==================================================

const borde = { style: BorderStyle.SINGLE, size: 4, color: "A6A6A6" };
const bordes = { top: borde, bottom: borde, left: borde, right: borde };
const sinBorde = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const sinBordes = { top: sinBorde, bottom: sinBorde, left: sinBorde, right: sinBorde };

const t = (text, o = {}) => new TextRun({ text, font: FUENTE, ...o });
const p = (children, o = {}) =>
  new Paragraph({ children: Array.isArray(children) ? children : [t(children)], ...o });
const vacio = (n = 1) => Array.from({ length: n }, () => p(""));

function celda(texto, ancho, o = {}) {
  const { fondo, negrita, color, alin = AlignmentType.LEFT, tam = 20 } = o;
  return new TableCell({
    width: { size: ancho, type: WidthType.DXA },
    borders: o.sinBordes ? sinBordes : bordes,
    shading: fondo ? { fill: fondo, type: ShadingType.CLEAR, color: "auto" } : undefined,
    margins: { top: 60, bottom: 60, left: 110, right: 110 },
    verticalAlign: VerticalAlign.CENTER,
    children: [p([t(texto, { bold: negrita, color, size: tam })], { alignment: alin })],
  });
}

// Tabla con encabezado azul y filas alternas
function tabla(encabezados, filas, anchos) {
  const total = anchos.reduce((a, b) => a + b, 0);
  return new Table({
    width: { size: total, type: WidthType.DXA },
    columnWidths: anchos,
    rows: [
      new TableRow({
        tableHeader: true,
        children: encabezados.map((h, i) =>
          celda(h, anchos[i], { fondo: AZUL, negrita: true, color: "FFFFFF", alin: AlignmentType.CENTER })),
      }),
      ...filas.map((fila, r) => new TableRow({
        children: fila.map((v, i) => {
          let fondo = r % 2 === 1 ? "F2F2F2" : undefined;
          if (v === "CUMPLE") fondo = VERDE;
          if (v === "NO CUMPLE") fondo = ROJO;
          return celda(v, anchos[i], {
            fondo, negrita: v === "CUMPLE" || v === "NO CUMPLE",
            alin: i === 0 ? AlignmentType.LEFT : AlignmentType.CENTER,
          });
        }),
      })),
    ],
  });
}

const h1 = (txt) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [t(txt)] });
const h2 = (txt) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [t(txt)] });
const cuerpo = (txt) => p([t(txt)], { style: "Cuerpo" });
const instruccion = (txt) => p([t(txt, { italics: true, color: GRIS })], { style: "Cuerpo" });
const vineta = (txt) => p([t(txt)], { numbering: { reference: "vinetas", level: 0 }, style: "Cuerpo" });
const ecuacion = (txt, num) => new Paragraph({
  tabStops: [
    { type: TabStopType.CENTER, position: ANCHO / 2 },
    { type: TabStopType.RIGHT, position: TabStopPosition.MAX },
  ],
  spacing: { before: 120, after: 120 },
  children: [t("\t"), new TextRun({ text: txt, font: FUENTE_ECUACION, italics: true, size: 24 }),
    t(`\t(${num})`, { color: GRIS })],
});
const etiqueta = (txt) => p([t(txt, { bold: true, color: AZUL })], { spacing: { before: 160, after: 60 } });

// Recuadro de verificación (resultado de cada cálculo)
function verificacion(calc, adm, estado = "CUMPLE") {
  const w = [3120, 3120, 3120];
  return new Table({
    width: { size: ANCHO, type: WidthType.DXA },
    columnWidths: w,
    rows: [new TableRow({ children: [
      celda(`Calculado: ${calc}`, w[0], { fondo: AZUL_CLARO, alin: AlignmentType.CENTER }),
      celda(`Admisible: ${adm}`, w[1], { fondo: AZUL_CLARO, alin: AlignmentType.CENTER }),
      celda(estado, w[2], { fondo: estado === "CUMPLE" ? VERDE : ROJO, negrita: true, alin: AlignmentType.CENTER }),
    ] })],
  });
}

// ===================== PORTADA =====================
function filaDato(et, val) {
  return new TableRow({ children: [
    celda(et, 2800, { fondo: AZUL_CLARO, negrita: true, color: AZUL }),
    celda(val, 6560),
  ] });
}

const portada = [
  ...vacio(2),
  p([t("{{LOGO / NOMBRE DE LA EMPRESA}}", { bold: true, size: 24, color: GRIS })], { alignment: AlignmentType.CENTER }),
  ...vacio(4),
  p([t("MEMORIA DE CÁLCULO", { bold: true, size: 48, color: AZUL })], {
    alignment: AlignmentType.CENTER,
    border: { bottom: { style: BorderStyle.SINGLE, size: 18, color: AZUL, space: 8 } },
  }),
  p([t("{{TIPO DE CÁLCULO (estructural, eléctrico, hidráulico…)}}", { size: 26, color: GRIS })],
    { alignment: AlignmentType.CENTER, spacing: { before: 160 } }),
  ...vacio(3),
  new Table({
    width: { size: ANCHO, type: WidthType.DXA },
    columnWidths: [2800, 6560],
    rows: [
      filaDato("Proyecto", "{{NOMBRE_PROYECTO}}"),
      filaDato("Ubicación", "{{UBICACION}}"),
      filaDato("Cliente / Propietario", "{{CLIENTE}}"),
      filaDato("No. de documento", "{{CLAVE_DOCUMENTO}}"),
      filaDato("Revisión", "{{REV}}"),
      filaDato("Fecha", "{{FECHA}}"),
    ],
  }),
  ...vacio(4),
  new Table({
    width: { size: ANCHO, type: WidthType.DXA },
    columnWidths: [4680, 4680],
    rows: [
      new TableRow({ children: [
        celda("Elaboró", 4680, { fondo: AZUL, negrita: true, color: "FFFFFF", alin: AlignmentType.CENTER }),
        celda("Revisó", 4680, { fondo: AZUL, negrita: true, color: "FFFFFF", alin: AlignmentType.CENTER }),
      ] }),
      new TableRow({ height: { value: 1100, rule: "atLeast" }, children: [
        celda("", 4680), celda("", 4680),
      ] }),
      new TableRow({ children: [
        celda("{{RESPONSABLE}} Céd. Prof. {{CEDULA}}", 4680, { alin: AlignmentType.CENTER, tam: 18 }),
        celda("{{REVISOR}} Céd. Prof. {{CEDULA_REVISOR}}", 4680, { alin: AlignmentType.CENTER, tam: 18 }),
      ] }),
    ],
  }),
  p([new PageBreak()]),
];

// ===================== CONTROL DE REVISIONES + ÍNDICE =====================
const preliminares = [
  p([t("CONTROL DE REVISIONES", { bold: true, size: 28, color: AZUL })], { spacing: { after: 200 } }),
  tabla(["Rev.", "Fecha", "Descripción", "Elaboró", "Revisó"],
    [["0", "{{FECHA}}", "Emisión inicial", "{{INICIALES}}", "{{INICIALES}}"], ["", "", "", "", ""], ["", "", "", "", ""]],
    [800, 1500, 3860, 1600, 1600]),
  ...vacio(2),
  p([t("ÍNDICE", { bold: true, size: 28, color: AZUL })], { spacing: { after: 200 } }),
  new TableOfContents("Índice", { hyperlink: true, headingStyleRange: "1-2" }),
  instruccion("En Word: clic derecho sobre el índice → Actualizar campos → Actualizar toda la tabla."),
  p([new PageBreak()]),
];

// ===================== CUERPO =====================
const contenido = [
  h1("1. GENERALIDADES"),
  h2("1.1 Objetivo"),
  instruccion("{{Describir el propósito de esta memoria y el alcance del cálculo.}}"),
  h2("1.2 Alcance"),
  instruccion("{{Qué elementos o sistemas se calculan y cuáles quedan fuera.}}"),
  h2("1.3 Unidades"),
  cuerpo("Se emplea el Sistema Internacional de Unidades (SI), salvo indicación contraria."),

  h1("2. NORMATIVA Y REFERENCIAS"),
  cuerpo("El diseño y la revisión se realizan conforme a los siguientes documentos:"),
  tabla(["Clave", "Norma / documento", "Edición"],
    [["[1]", "{{NORMA_1}}", "{{AÑO}}"], ["[2]", "{{NORMA_2}}", "{{AÑO}}"], ["[3]", "{{NORMA_3}}", "{{AÑO}}"]],
    [1000, 6860, 1500]),

  h1("3. DESCRIPCIÓN DEL PROYECTO"),
  instruccion("{{Descripción general, geometría, planos de referencia y condiciones del sitio.}}"),

  h1("4. MATERIALES Y PROPIEDADES"),
  tabla(["Material", "Propiedad", "Símbolo", "Valor", "Unidad", "Ref."],
    [["{{MATERIAL}}", "{{PROPIEDAD}}", "{{X}}", "{{VALOR}}", "{{UNIDAD}}", "[1]"],
     ["{{MATERIAL}}", "{{PROPIEDAD}}", "{{X}}", "{{VALOR}}", "{{UNIDAD}}", "[1]"]],
    [1900, 2300, 1100, 1400, 1460, 1200]),

  h1("5. CARGAS Y SOLICITACIONES"),
  h2("5.1 Cargas consideradas"),
  tabla(["Tipo", "Descripción", "Valor", "Unidad"],
    [["{{TIPO}}", "{{DESCRIPCION}}", "{{VALOR}}", "{{UNIDAD}}"],
     ["{{TIPO}}", "{{DESCRIPCION}}", "{{VALOR}}", "{{UNIDAD}}"]],
    [1800, 4560, 1500, 1500]),
  h2("5.2 Combinaciones de carga"),
  vineta("{{Combinación 1: 1.3 CM + 1.5 CV}}"),
  vineta("{{Combinación 2: …}}"),

  h1("6. CRITERIOS Y METODOLOGÍA DE CÁLCULO"),
  instruccion("{{Hipótesis, modelo de análisis, software utilizado (nombre y versión) y criterios de aceptación.}}"),

  h1("7. DESARROLLO DE LOS CÁLCULOS"),
  h2("7.1 {{ELEMENTO_1}}"),
  etiqueta("Datos"),
  tabla(["Parámetro", "Símbolo", "Valor", "Unidad"],
    [["{{Parámetro}}", "{{x}}", "{{valor}}", "{{unidad}}"], ["{{Parámetro}}", "{{y}}", "{{valor}}", "{{unidad}}"]],
    [3960, 1600, 2000, 1800]),
  etiqueta("Fórmula"),
  ecuacion("{{R = f(x, y)}}", "7.1"),
  etiqueta("Sustitución y resultado"),
  ecuacion("{{R = … = valor unidad}}", "7.2"),
  etiqueta("Verificación"),
  verificacion("{{valor}}", "{{límite}}", "CUMPLE"),

  h1("8. RESUMEN DE RESULTADOS"),
  tabla(["Elemento", "Parámetro", "Calculado", "Admisible", "Relación", "Estado"],
    [["{{ELEMENTO}}", "{{PARAM}}", "{{VALOR}}", "{{LÍMITE}}", "{{0.00}}", "CUMPLE"],
     ["{{ELEMENTO}}", "{{PARAM}}", "{{VALOR}}", "{{LÍMITE}}", "{{0.00}}", "NO CUMPLE"]],
    [1900, 1800, 1400, 1400, 1260, 1600]),

  h1("9. CONCLUSIONES Y RECOMENDACIONES"),
  instruccion("{{Resumen de resultados, cumplimiento normativo y recomendaciones constructivas.}}"),

  h1("10. ANEXOS"),
  vineta("Anexo A. {{Planos}}"),
  vineta("Anexo B. {{Salidas de software}}"),
  vineta("Anexo C. {{Tablas y catálogos}}"),
];

// ===================== ENCABEZADO Y PIE =====================
const encabezado = new Header({ children: [new Paragraph({
  tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }],
  border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: AZUL, space: 4 } },
  children: [t("{{NOMBRE_PROYECTO}}", { size: 16, color: GRIS }),
    t("\tMEMORIA DE CÁLCULO", { size: 16, bold: true, color: AZUL })],
})] });

const pie = new Footer({ children: [new Paragraph({
  tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }],
  border: { top: { style: BorderStyle.SINGLE, size: 4, color: "A6A6A6", space: 4 } },
  children: [t("{{CLAVE_DOCUMENTO}}  ·  Rev. {{REV}}", { size: 16, color: GRIS }),
    t("\tPágina ", { size: 16, color: GRIS }),
    new TextRun({ children: [PageNumber.CURRENT], font: FUENTE, size: 16, color: GRIS }),
    t(" de ", { size: 16, color: GRIS }),
    new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FUENTE, size: 16, color: GRIS })],
})] });

// ===================== DOCUMENTO =====================
const doc = new Document({
  creator: "{{RESPONSABLE}}",
  title: "Memoria de cálculo",
  styles: {
    default: { document: { run: { font: FUENTE, size: 21 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FUENTE, size: 26, bold: true, color: AZUL },
        paragraph: { spacing: { before: 360, after: 160 }, keepNext: true, outlineLevel: 0,
          border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: AZUL, space: 2 } } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FUENTE, size: 22, bold: true, color: AZUL },
        paragraph: { spacing: { before: 240, after: 100 }, keepNext: true, outlineLevel: 1 } },
      { id: "Cuerpo", name: "Cuerpo", basedOn: "Normal", quickFormat: true,
        run: { font: FUENTE, size: 21 },
        paragraph: { alignment: AlignmentType.JUSTIFIED, spacing: { after: 120, line: 288 } } },
    ],
  },
  numbering: { config: [{ reference: "vinetas", levels: [{ level: 0, format: LevelFormat.BULLET, text: "▪",
    alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 270 } } } }] }] },
  features: { updateFields: true },
  sections: [
    { // Portada sin encabezado ni pie
      properties: { page: { size: { width: 12240, height: 15840 },
        margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } },
      children: portada,
    },
    {
      properties: { page: { size: { width: 12240, height: 15840 },
        margin: { top: 1440, bottom: 1200, left: 1440, right: 1440, header: 600, footer: 500 } } },
      headers: { default: encabezado },
      footers: { default: pie },
      children: [...preliminares, ...contenido],
    },
  ],
});

const salida = path.join(__dirname, "memoria-de-calculo.docx");
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(salida, buf); console.log("Generado:", salida); });
