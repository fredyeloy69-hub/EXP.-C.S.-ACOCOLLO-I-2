import {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType,
  TableLayoutType, BorderStyle, ShadingType, VerticalAlign, AlignmentType, HeightRule,
} from "docx";
import JSZip from "jszip";
import jsPDF from "jspdf";
import autoTable from "jspdf-autotable";
import { clasificarHojaMm } from "./formatosHoja";

// =====================================================================
//  RELACIÓN DE PLANOS — Visor Acocollo
//  Un archivo POR ESPECIALIDAD (carpeta de 2.º nivel de la carpeta madre,
//  ej. "5. INSTALACIONES SANITARIAS"), en Word (.docx) y en PDF. Si dentro de
//  la especialidad hay varias carpetas con planos, todos van en UNA misma
//  tabla, con la columna CARPETA que indica el código de la carpeta de Drive
//  de donde sale cada plano. Cada botón baja un ZIP con todas las especialidades.
// =====================================================================

const CODIGO_PROYECTO = "ACOCOLLO";
const FUENTE = "Arial";

const PAGINA_A4 = {
  size: { width: 11906, height: 16838 },
  margin: { top: 1440, bottom: 1300, left: 1559, right: 1275 },
};

const PALABRAS_CONTENEDOR = [
  "PDF", "EDITABLE", "EDITABLES", "EXCEL", "PLANILLA", "PLANILLAS",
  "CAD", "DWG", "WORD", "DOC", "DOCX", "RVT", "REVIT",
];

function comparaNatural(a, b) {
  return (a || "").localeCompare(b || "", undefined, { numeric: true, sensitivity: "base" });
}

function extraerNumeroYDescripcion(nombre) {
  const texto = (nombre || "").trim();
  const match = texto.match(/^(\d+(?:\.\d+)*)[\.\_\-\s]+(.+)$/);
  if (match && match[2].trim()) {
    return { numero: match[1], descripcion: match[2].trim() };
  }
  return { numero: "", descripcion: texto };
}

function partesRuta(carpeta) {
  return (carpeta.ruta || carpeta.nombre || "").split(" / ").map((s) => s.trim()).filter(Boolean);
}

function esCarpetaContenedor(nombre) {
  const upper = (nombre || "").toUpperCase();
  return PALABRAS_CONTENEDOR.some((palabra) => upper.includes(palabra));
}

function nombreArchivoSeguro(texto) {
  return (texto || "").replace(/[^a-zA-Z0-9]+/g, "_");
}

function hoyISO() {
  return new Date().toISOString().slice(0, 10);
}

const FORMATOS = ["A4", "A3", "A2", "A1", "A0"];

// Formato por el TAMAÑO REAL de cada hoja del PDF (mismo criterio que el
// reporte de Material de Impresión). Devuelve { A1: 3, A3: 1, ... } o null
// si el PDF todavía no fue analizado.
function formatosRealesDelPdf(archivo) {
  if (!archivo.formatos || archivo.paginas == null) return null;
  const formatos = { A4: 0, A3: 0, A2: 0, A1: 0, A0: 0 };
  const tam = Array.isArray(archivo.tamanos) ? archivo.tamanos : null;
  const sumaTam = tam ? tam.reduce((s, t) => s + (t.n || 0), 0) : 0;

  if (tam && sumaTam === archivo.paginas) {
    for (const t of tam) formatos[clasificarHojaMm(t.mm[0], t.mm[1]).formato] += t.n;
    return formatos;
  }
  for (const f of FORMATOS) formatos[f] = (archivo.formatos && archivo.formatos[f]) || 0;
  for (const x of archivo.aprox || []) {
    const [c, l] = String(x.mm).split("x").map(Number);
    if (!(c > 0) || !(l > 0)) continue;
    if (formatos[x.formato] != null) formatos[x.formato] = Math.max(0, formatos[x.formato] - x.n);
    formatos[clasificarHojaMm(c, l).formato] += x.n;
  }
  return formatos;
}

function formatoDeTexto(texto) {
  const m = (texto || "").match(/(?:^|[^A-Z0-9])A-?([0-4])(?![0-9A-Z])/i);
  return m ? `A${m[1]}` : null;
}

// "A1" → "A-1" (así se escribe en las tablas de los informes)
function formatoParaTabla(f) {
  return f ? f.replace(/^A(\d)$/, "A-$1") : "";
}

// Formato del plano: 1º tamaño real del PDF; 2º si aún no se analizó, el
// nombre del archivo; 3º el nombre de las carpetas. Si no hay nada, vacío —
// nunca se adivina.
function formatoDelPlano(archivo, partesCarpeta, restoNombre) {
  const reales = formatosRealesDelPdf(archivo);
  if (reales) {
    const presentes = FORMATOS.filter((f) => reales[f] > 0).sort((a, b) => reales[b] - reales[a]);
    if (presentes.length > 0) {
      return { texto: presentes.map(formatoParaTabla).join(" / "), fuente: "real", mixto: presentes.length > 1 };
    }
  }
  // Se busca en el nombre SIN el código de lámina, para no confundir la
  // lámina "A-1" con el formato A1.
  const porNombre = formatoDeTexto(restoNombre);
  if (porNombre) return { texto: formatoParaTabla(porNombre), fuente: "nombre", mixto: false };
  for (const seg of [...partesCarpeta].reverse()) {
    const porCarpeta = formatoDeTexto(seg);
    if (porCarpeta && /^\s*A-?[0-4]\s*$/i.test(seg)) return { texto: formatoParaTabla(porCarpeta), fuente: "carpeta", mixto: false };
  }
  return { texto: "", fuente: null, mixto: false };
}

// Respaldo cuando el rótulo no se pudo leer: saca la lámina del NOMBRE DEL
// ARCHIVO, esté donde esté ("PU-01 PLANO DE UBICACION", "CORTES GENERALES
// MAYO PG-03", "PLANO-A-01-PLANIMETRIA"…) y deja el resto como nombre.
const RE_LAMINA_EN_NOMBRE = /(^|[^A-Z0-9Ñ])([A-ZÑ]{1,4}\d{0,2})\s*-\s*(\d{1,3})(?![0-9])/gi;

function separarLaminaYNombre(nombreArchivo) {
  let base = (nombreArchivo || "").replace(/\.pdf$/i, "").replace(/_/g, " ").replace(/\s+/g, " ").trim();
  let lamina = "";
  let prefijo = "";
  const coincidencias = [...base.matchAll(RE_LAMINA_EN_NOMBRE)];
  if (coincidencias.length > 0) {
    const m = coincidencias[coincidencias.length - 1]; // el código suele ir al final o al inicio; se toma el último
    prefijo = m[2].toUpperCase();
    lamina = `${prefijo}-${m[3]}`;
    base = (base.slice(0, m.index) + m[1] + base.slice(m.index + m[0].length)).trim();
  }
  const restoNombre = base;
  const nombre = base
    .replace(/^\d+(?:\.\d+)*[\s.\-]+/, "") // numeración inicial "3." / "05 -"
    .replace(/(?<=[A-ZÑ]{2})-(?=[A-ZÑ]{2})/gi, " ") // "GENERAL-MAYO" → "GENERAL MAYO"
    .replace(/\s*-{2,}\s*/g, " ") // "PLANO--PLANIMETRIA" (quedó al quitar la lámina)
    .replace(/^PLANO\s*-+\s*/i, "PLANO ")
    .replace(/[\s\-(]*\bA-?[0-4]\b\)?\s*$/i, "") // formato al final ("... A2")
    .replace(/^[\s\-.,:]+|[\s\-.,:]+$/g, "")
    .replace(/\s+/g, " ")
    .trim()
    .toUpperCase();
  return { lamina, prefijo, nombre, restoNombre };
}

// --- Qué carpetas entran a la Relación de Planos ---
// Solo carpetas cuyo nombre dice PLANO, PLANOS, PLANIMETRÍA, PLANIMETRÍAS
// (con o sin tilde). NO entran "PLAN DE …", "PLANILLA", etc.
const RE_CARPETA_PLANOS = /(^|[^A-ZÑÁÉÍÓÚ])(PLANOS?|PLANIMETR[IÍ]AS?)(?![A-ZÑÁÉÍÓÚ])/i;
// Subcarpetas o archivos de DOCUMENTOS que se descartan aunque estén dentro
// de una carpeta de planos (memorias, metrados, anexos, renders, fotos…).
const RE_DOCUMENTO =
  /MEMORIA|ESPECIFICACI|METRADO|PRESUPUEST|(^|[^A-Z])ANEXOS?(?![A-Z])|INFORME|FOTOGR[AÁ]F|(^|[^A-Z])FOTOS?(?![A-Z])|CERTIFICAD|(^|[^A-Z])ACTAS?(?![A-Z])|CRONOGRAMA|(^|[^A-Z])COSTOS?(?![A-Z])|AN[AÁ]LISIS|RENDER|MODELADO|(^|[^A-Z0-9])3D(?![A-Z])/i;

// Índice de la carpeta de planos dentro de la ruta, o -1 si la carpeta NO
// debe entrar (no hay carpeta de planos, o está dentro de una de documentos).
function indiceCarpetaPlanos(partes) {
  let idx = -1;
  for (let i = 1; i < partes.length; i++) {
    if (RE_CARPETA_PLANOS.test(partes[i]) && !RE_DOCUMENTO.test(partes[i])) {
      idx = i;
      break;
    }
  }
  if (idx < 0) return -1;
  for (let i = idx + 1; i < partes.length; i++) {
    if (RE_DOCUMENTO.test(partes[i])) return -1; // ej. "8.2 PLANOS / MEMORIA DESCRIPTIVA"
  }
  return idx;
}

// También lo usa page.js para medir SOLO los PDFs de estas carpetas.
export function esCarpetaDeListaPlanos(ruta) {
  return indiceCarpetaPlanos((ruta || "").split(" / ").map((x) => x.trim()).filter(Boolean)) >= 0;
}

// Especialidad por palabras clave (del rótulo, nombre del plano, archivo o carpeta).
// El orden importa: "PLANO CONT.-EST-BLOQUE 1" es ESTRUCTURAS (no CONT).
const ESPECIALIDADES = [
  [/ESTRUCTUR|(^|[^A-Z])EST(?![A-Z])/i, "ESTRUCTURAS"],
  [/SANITARI|(^|[^A-Z])IISS(?![A-Z])/i, "INST. SANITARIAS"],
  [/EL[EÉ]CTRIC|(^|[^A-Z])IIEE(?![A-Z])/i, "INST. ELÉCTRICAS"],
  [/TELECOM|COMUNICACION/i, "COMUNICACIONES"],
  [/MOBILIARIO|EQUIPAMIENTO/i, "EQUIPAMIENTO"],
  [/EVACUACI|SE[ÑN]ALIZACI/i, "EVACUACIÓN Y SEÑALIZACIÓN"],
  [/ARQUITECT|(^|[^A-Z])ARQ(?![A-Z])/i, "ARQUITECTURA"],
  [/MEC[AÁ]NIC/i, "INST. MECÁNICAS"],
  [/PROVISIONAL/i, "OBRAS PROVISIONALES"],
  [/CONTINGENCIA|(^|[^A-Z])CONT(?![A-Z])/i, "CONT"],
];

function especialidadDe(...textos) {
  for (const t of textos) {
    if (!t) continue;
    for (const [re, nombre] of ESPECIALIDADES) if (re.test(t)) return nombre;
  }
  return "";
}

// Código de agrupación (columna CÓDIGO), en este orden:
//  1) BLOQUE del rótulo ("A1", "BLOQUE B" → "B") o subcarpeta "BLOQUE …"
//     — un bloque tiene varios planos
//  2) planos de DETALLE → "DETALLES"
//  3) lámina con código propio de 2+ letras: PU, PZ, PG, EV, SE, CONT…
//  4) si no (lámina "D-03", "01"…), la ESPECIALIDAD: ESTRUCTURAS, ARQUITECTURA…
function codigoDelPlano({ bloqueRotulo, partes, idxPlanos, lamina, nombre, nombreArchivo, especialidadRotulo }) {
  if (bloqueRotulo) return bloqueRotulo.replace(/^BLOQUE\s*[:\-]?\s*/i, "").trim().toUpperCase();
  const subBloque = partes.slice(idxPlanos + 1).reverse().find((s) => /^\s*(?:\d+(?:\.\d+)*[.\-_\s]+)?BLOQUE\s+\S/i.test(s));
  if (subBloque) return subBloque.replace(/^\s*(?:\d+(?:\.\d+)*[.\-_\s]+)?BLOQUE\s+/i, "").trim().toUpperCase();

  const m = (lamina || "").match(/^([A-ZÑ]+)\d{0,2}-/i);
  const prefijo = m ? m[1].toUpperCase() : "";
  if (/DETALLE/i.test(nombre || "") && prefijo.length <= 1) return "DETALLES";
  if (prefijo.length >= 2) return (lamina.match(/^([A-ZÑ]+\d{0,2})-/i) || [, prefijo])[1].toUpperCase();

  // partes[0] es la carpeta madre (PLAN DE CONTINGENCIA…): no se usa para adivinar la especialidad
  const esp = especialidadDe(especialidadRotulo, nombre, nombreArchivo, ...partes.slice(1).reverse());
  return esp || prefijo;
}

// Quita el sufijo "LAYOUT1" (nombre de la pestaña de AutoCAD que queda pegado
// al nombre del plano) y los guiones/espacios que quedan sobrando al final.
function limpiarNombrePlano(texto) {
  return (texto || "")
    .replace(/[\s\-_.]*\bLAYOUT[\s_-]*\d*\b/gi, "")
    .replace(/\s+/g, " ")
    .replace(/[\s\-_.,:]+$/g, "")
    .trim();
}

// Código de la carpeta de Drive donde viven los planos ("5.6.2"): el ítem de la
// carpeta de planos o, si esa no lleva número, el de la carpeta numerada más
// cercana hacia arriba (sin contar la carpeta madre).
function codigoDeCarpeta(partes, idx) {
  for (let k = idx; k >= 1; k--) {
    const { numero } = extraerNumeroYDescripcion(partes[k]);
    if (numero) return numero;
  }
  return "";
}

/**
 * Arma la relación de planos de una carpeta madre (área).
 * Especialidad = carpeta de 2.º nivel (partes[1]). TODAS las carpetas de planos
 * que haya dentro de ella se juntan en una sola lista. Solo se listan PDFs.
 * @returns {{especialidades: Array<{clave:string,titulo:string,planos:Array}>, avisos:string[]}}
 */
export function armarRelacionPlanos(carpetasDelArea) {
  const grupos = {};
  const avisos = [];
  let omitidasA4 = 0;

  for (const c of carpetasDelArea) {
    const partes = partesRuta(c);
    const idx = indiceCarpetaPlanos(partes);
    if (idx < 0 || partes.length < 2) continue;

    const pdfs = (c.archivos || []).filter(
      (a) => (a.tipo === "pdf" || /\.pdf$/i.test(a.nombre || "")) && !RE_DOCUMENTO.test(a.nombre || "")
    );
    if (pdfs.length === 0) continue;

    const clave = partes[1];
    const titulo = clave.toUpperCase();
    if (!grupos[clave]) grupos[clave] = { clave, titulo, planos: [] };

    const carpetaCodigo = codigoDeCarpeta(partes, idx);
    const rutaPlanos = partes.slice(1, idx + 1).join(" / ");
    const subcarpetaClave = partes
      .slice(idx + 1)
      .filter((s) => !esCarpetaContenedor(s) && !/^\s*A-?[0-4]\s*$/i.test(s))
      .join(" / ");

    for (const archivo of pdfs) {
      const desdeNombre = separarLaminaYNombre(archivo.nombre);
      const rotulos = Array.isArray(archivo.rotulos) && archivo.rotulos.length > 0 ? archivo.rotulos : null;
      const formatoArchivo = formatoDelPlano(archivo, partes, desdeNombre.restoNombre);
      const ordenBase = `${rutaPlanos} / ${subcarpetaClave ? "1" : "0"} / ${subcarpetaClave} / ${archivo.nombre || ""}`;

      const hojas = rotulos || [null];
      hojas.forEach((r, k) => {
        const unaSola = hojas.length === 1;
        const lamina = (r && r.lamina) || (unaSola ? desdeNombre.lamina : "");
        const nombre = limpiarNombrePlano(
          (r && r.plano) ||
            (unaSola ? desdeNombre.nombre : "") ||
            (archivo.nombre || "").replace(/\.pdf$/i, "").toUpperCase()
        );
        let formato = formatoArchivo.texto;
        if (r && Array.isArray(r.mm) && r.mm[0] > 0) {
          formato = formatoParaTabla(clasificarHojaMm(r.mm[0], r.mm[1]).formato);
        } else if (!unaSola) {
          formato = "";
        }
        // Hoja A4 sin N° de lámina = documento (memoria, imagen suelta…), no plano.
        if (!lamina && /^A-4$/.test(formato)) {
          omitidasA4 += 1;
          return;
        }
        grupos[clave].planos.push({
          orden: `${ordenBase} / ${String(k).padStart(3, "0")}`,
          codigo: codigoDelPlano({
            bloqueRotulo: r && r.bloque,
            partes,
            idxPlanos: idx,
            lamina,
            nombre,
            nombreArchivo: archivo.nombre,
            especialidadRotulo: r && r.especialidad,
          }),
          nombre,
          lamina,
          formato,
          carpeta: carpetaCodigo,
        });
        const ref = unaSola ? archivo.nombre : `${archivo.nombre} (hoja ${r ? r.p : k + 1})`;
        if (!lamina) avisos.push(`Sin N° de lámina (${titulo}): ${ref} — no se leyó en el rótulo ni en el nombre`);
        if (!formato) avisos.push(`Sin formato (${titulo}): ${ref} — ${archivo.errorFormato ? archivo.errorFormato : "el PDF no se pudo medir (vuelve a exportar para reintentar)"}`);
      });

      if (!rotulos && formatoArchivo.mixto) {
        avisos.push(`Varios formatos en un solo PDF (${titulo}): ${archivo.nombre} → ${formatoArchivo.texto}`);
      }
      if (!rotulos && archivo.paginas > 1) {
        avisos.push(`PDF con ${archivo.paginas} hojas sin rótulo legible (${titulo}): ${archivo.nombre} — se listó como 1 plano`);
      }
    }
  }

  if (omitidasA4 > 0) {
    avisos.unshift(`Se omitieron ${omitidasA4} hoja(s) A4 sin N° de lámina (documentos, no planos).`);
  }

  const especialidades = Object.values(grupos)
    .sort((a, b) => comparaNatural(a.clave, b.clave))
    .map((g) => ({ ...g, planos: g.planos.sort((a, b) => comparaNatural(a.orden, b.orden)) }))
    .filter((g) => g.planos.length > 0);

  return { especialidades, avisos };
}

// Filas de CÓDIGO combinadas: cuántas filas seguidas comparten el mismo código.
function calcularSpans(planos) {
  const spans = new Array(planos.length).fill(0); // 0 = celda absorbida por la de arriba
  for (let i = 0; i < planos.length; ) {
    let j = i + 1;
    if (planos[i].codigo) {
      while (j < planos.length && planos[j].codigo === planos[i].codigo) j++;
    }
    spans[i] = j - i;
    i = j;
  }
  return spans;
}

const ENCABEZADOS = ["ORDEN", "CÓDIGO", "NOMBRE DE PLANO", "N° DE LÁMINA", "FORMATO", "CARPETA"];

// =====================================================================
//  WORD
// =====================================================================
const ANCHOS = [800, 1100, 3500, 1300, 1000, 1200]; // ORDEN · CÓDIGO · NOMBRE · LÁMINA · FORMATO · CARPETA
const ANCHO_TABLA = ANCHOS.reduce((s, x) => s + x, 0);
const GRIS_ENCABEZADO = "D8D8D8";
const BORDE = { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF" };
const BORDES_TABLA = { top: BORDE, bottom: BORDE, left: BORDE, right: BORDE, insideHorizontal: BORDE, insideVertical: BORDE };
const MARGEN_CELDA = { top: 30, bottom: 30, left: 70, right: 70 };

function celda(texto, ancho, { negrita = false, centrado = true, fondo = null, columnSpan, rowSpan } = {}) {
  return new TableCell({
    width: { size: ancho, type: WidthType.DXA },
    columnSpan,
    rowSpan,
    verticalAlign: VerticalAlign.CENTER,
    margins: MARGEN_CELDA,
    shading: fondo ? { type: ShadingType.CLEAR, color: "auto", fill: fondo } : undefined,
    children: [
      new Paragraph({
        alignment: centrado ? AlignmentType.CENTER : AlignmentType.LEFT,
        spacing: { before: 0, after: 0 },
        children: [new TextRun({ text: texto || "", bold: negrita, size: 16, font: FUENTE })],
      }),
    ],
  });
}

function tablaPlanosDocx(esp) {
  const filas = [
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      height: { value: 330, rule: HeightRule.ATLEAST },
      children: [
        celda(`RELACIÓN DE PLANOS – ${esp.titulo}`, ANCHO_TABLA, { negrita: true, fondo: GRIS_ENCABEZADO, columnSpan: 6 }),
      ],
    }),
    new TableRow({
      tableHeader: true,
      cantSplit: true,
      height: { value: 450, rule: HeightRule.ATLEAST },
      children: ENCABEZADOS.map((t, i) => celda(t, ANCHOS[i], { negrita: true, fondo: GRIS_ENCABEZADO })),
    }),
  ];

  const planos = esp.planos;
  const spans = calcularSpans(planos);
  planos.forEach((p, i) => {
    const celdas = [celda(String(i + 1), ANCHOS[0], { negrita: true })];
    if (spans[i] > 0) {
      celdas.push(celda(p.codigo, ANCHOS[1], { negrita: true, rowSpan: spans[i] > 1 ? spans[i] : undefined }));
    }
    celdas.push(celda(p.nombre, ANCHOS[2], { centrado: false }));
    celdas.push(celda(p.lamina, ANCHOS[3]));
    celdas.push(celda(p.formato, ANCHOS[4]));
    celdas.push(celda(p.carpeta, ANCHOS[5], { negrita: true }));
    filas.push(new TableRow({ cantSplit: true, height: { value: 280, rule: HeightRule.ATLEAST }, children: celdas }));
  });

  return new Table({
    width: { size: ANCHO_TABLA, type: WidthType.DXA },
    columnWidths: ANCHOS,
    layout: TableLayoutType.FIXED,
    alignment: AlignmentType.CENTER,
    borders: BORDES_TABLA,
    rows: filas,
  });
}

async function docxDeEspecialidad(areaNombre, esp) {
  const doc = new Document({
    creator: "Visor Acocollo",
    title: `Relación de Planos — ${esp.titulo}`,
    styles: { default: { document: { run: { font: FUENTE, size: 20 } } } },
    sections: [{ properties: { page: PAGINA_A4 }, children: [tablaPlanosDocx(esp), new Paragraph({ children: [] })] }],
  });
  return Packer.toBlob(doc);
}

// =====================================================================
//  PDF (jsPDF + autoTable)
// =====================================================================
async function pdfDeEspecialidad(areaNombre, esp) {
  const doc = new jsPDF({ unit: "mm", format: "a4", orientation: "portrait" });
  const margenIzq = 20;
  const margenDer = 15;
  const anchoUtil = 210 - margenIzq - margenDer;
  const k = anchoUtil / ANCHO_TABLA;

  const spans = calcularSpans(esp.planos);
  const body = [];
  esp.planos.forEach((p, i) => {
    const fila = [{ content: String(i + 1), styles: { fontStyle: "bold", halign: "center" } }];
    if (spans[i] > 0) {
      fila.push({ content: p.codigo || "", rowSpan: spans[i], styles: { fontStyle: "bold", halign: "center", valign: "middle" } });
    }
    fila.push({ content: p.nombre || "", styles: { halign: "left" } });
    fila.push({ content: p.lamina || "", styles: { halign: "center" } });
    fila.push({ content: p.formato || "", styles: { halign: "center" } });
    fila.push({ content: p.carpeta || "", styles: { fontStyle: "bold", halign: "center" } });
    body.push(fila);
  });

  const estiloCab = { fillColor: [216, 216, 216], textColor: 0, fontStyle: "bold", halign: "center", valign: "middle" };
  autoTable(doc, {
    startY: 25,
    margin: { top: 20, left: margenIzq, right: margenDer, bottom: 18 },
    tableWidth: anchoUtil,
    theme: "grid",
    head: [
      [{ content: `RELACIÓN DE PLANOS – ${esp.titulo}`, colSpan: 6, styles: estiloCab }],
      ENCABEZADOS.map((t) => ({ content: t, styles: estiloCab })),
    ],
    body,
    showHead: "everyPage",
    styles: { font: "helvetica", fontSize: 8, cellPadding: 1.6, lineColor: [191, 191, 191], lineWidth: 0.2, textColor: 0, valign: "middle" },
    columnStyles: Object.fromEntries(ANCHOS.map((w, i) => [i, { cellWidth: w * k }])),
    rowPageBreak: "avoid",
  });
  return doc.output("blob");
}

// =====================================================================
//  ZIP con un archivo por especialidad
// =====================================================================
function descargarBlob(blob, nombre) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = nombre;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

/**
 * Genera la relación de planos de una carpeta madre y baja un ZIP con UN
 * archivo por especialidad.
 * @param {"docx"|"pdf"} formato
 * @returns {Promise<{avisos:string[], totalPlanos:number, totalEspecialidades:number}>}
 */
export async function generarListaPlanosZip(areaNombre, carpetasDelArea, formato = "docx") {
  const { especialidades, avisos } = armarRelacionPlanos(carpetasDelArea);
  const totalPlanos = especialidades.reduce((s, e) => s + e.planos.length, 0);
  if (especialidades.length === 0) return { avisos, totalPlanos: 0, totalEspecialidades: 0 };

  const zip = new JSZip();
  const usados = new Set();
  for (const esp of especialidades) {
    const blob = formato === "pdf" ? await pdfDeEspecialidad(areaNombre, esp) : await docxDeEspecialidad(areaNombre, esp);
    let base = `Relacion_de_Planos_${nombreArchivoSeguro(esp.clave).replace(/^_+|_+$/g, "") || "ESPECIALIDAD"}`;
    let nombre = `${base}.${formato}`;
    for (let n = 2; usados.has(nombre); n++) nombre = `${base}_${n}.${formato}`;
    usados.add(nombre);
    zip.file(nombre, blob);
  }
  const contenido = await zip.generateAsync({ type: "blob", compression: "DEFLATE" });
  descargarBlob(contenido, `Relacion_de_Planos_${CODIGO_PROYECTO}_${nombreArchivoSeguro(areaNombre)}_${formato.toUpperCase()}_${hoyISO()}.zip`);
  return { avisos, totalPlanos, totalEspecialidades: especialidades.length };
}
