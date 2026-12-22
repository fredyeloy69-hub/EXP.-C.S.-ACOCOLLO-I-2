import { adminDb } from "./firebaseAdmin";
import { scanDriveTree, getUltimoActorDeItem, getActividadDrive, getPersonasConAcceso, getDriveClient } from "./googleDrive";
import { FieldValue } from "firebase-admin/firestore";
import { createHash } from "crypto";

// Forma estable (claves ordenadas, sin undefined) para comparar "lo ya guardado"
// con "lo que se iba a guardar" y NO reescribir lo que no cambió (ahorra cuota).
function estable(v) {
  if (v === undefined) return undefined;
  if (v === null || typeof v !== "object") return v;
  if (Array.isArray(v)) return v.map((x) => { const e = estable(x); return e === undefined ? null : e; });
  if (typeof v.toMillis === "function") return { __ts: v.toMillis() };
  const o = {};
  for (const k of Object.keys(v).sort()) {
    const x = estable(v[k]);
    if (x !== undefined) o[k] = x;
  }
  return o;
}
function huellaCorta(obj) {
  try {
    return createHash("sha1").update(JSON.stringify(estable(obj))).digest("base64");
  } catch (e) {
    return null;
  }
}

const FOLDER_MIME = "application/vnd.google-apps.folder";
const WORD_EXT = [".docx", ".doc"];
const EXCEL_EXT = [".xlsx", ".xls"];
// DWG = plano editable de AutoCAD (el ORIGINAL). El .bak es solo su respaldo
// automático, NO es un archivo original — no cuenta para pedir su propio PDF.
const DWG_EXT = [".dwg"];
// RVT = modelo 3D de Revit (BIM). Igual que DWG, es un "editable" que necesita su PDF para imprimir.
const RVT_EXT = [".rvt", ".rte", ".rfa"];
// Otros formatos de modelo/cálculo estructural que también son "editables"
// originales — igual regla que DWG/RVT: necesitan al menos 1 PDF propio.
const MODELO_EXT = [".s2k", ".mcdx", ".msh", ".xsdm", ".fdb"];
// Archivos "basura" — se generan solos (logs, temporales, cachés de software
// tipo SAP2000/ETABS/AutoCAD) y NUNCA necesitan su propio PDF. Se reconocen
// como archivos (no quedan sueltos como "otro" sin explicación) pero no
// cuentan para nada en la regla de completitud.
const BASURA_EXT = [".out", ".tlog", ".ico"];
const BASURA_PREFIJO = /^k_/i; // ej. "K_NombreDelArchivo..." (temporales de SAP2000/ETABS)

// Muestra "Nombre (correo@ejemplo.com)" si hay ambos datos disponibles;
// si solo hay uno de los dos, muestra ese; si no hay ninguno, "Desconocido".
function formatearUsuario(nombre, correo) {
  if (nombre && correo) return `${nombre} (${correo})`;
  return nombre || correo || "Desconocido";
}

// Calcula "YYYY-MM-DD" en HORA DE LIMA, sin importar en qué huso horario corra
// el código (Vercel corre en UTC, el navegador del usuario en hora de Lima).
// Antes se usaba new Date().toISOString().slice(0,10), que da la fecha en UTC —
// si algo pasaba después de las 7pm hora Perú, quedaba registrado como "el día
// siguiente" y no coincidía con lo que la persona veía en su calendario.
export function fechaLimaISO(fecha) {
  const partes = new Intl.DateTimeFormat("en-CA", {
    timeZone: "America/Lima",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  }).formatToParts(fecha);
  const obj = {};
  for (const p of partes) obj[p.type] = p.value;
  return `${obj.year}-${obj.month}-${obj.day}`;
}

function getExt(name) {
  const lower = name.toLowerCase();
  const match = lower.match(/\.[a-z0-9]+$/);
  return match ? match[0] : "";
}

function classifyFile(name) {
  const ext = getExt(name);
  const nombreSinExt = name.slice(0, name.length - ext.length);
  if (BASURA_PREFIJO.test(nombreSinExt) || BASURA_EXT.includes(ext)) return "basura";
  if (ext === ".pdf") return "pdf";
  // .bak es un RESPALDO (de cualquier archivo: .dwg.bak, .evo.bak, etc.), nunca
  // el original — se reconoce como archivo aparte pero jamás pide su propio PDF.
  if (ext === ".bak") return "respaldo";
  if (WORD_EXT.includes(ext)) return "word";
  if (EXCEL_EXT.includes(ext)) return "excel";
  if (DWG_EXT.includes(ext)) return "dwg";
  if (RVT_EXT.includes(ext)) return "rvt";
  if (MODELO_EXT.includes(ext)) return "modelo";
  return "otro";
}

function buildPath(id, nodes, rootId) {
  const parts = [];
  let current = nodes[id];
  while (current && current.id !== rootId) {
    parts.unshift(current.name);
    current = nodes[current.parentId];
  }
  return parts.join(" / ");
}

// Primer segmento de la ruta = área / especialidad (ej. "PROYECTO CONTINGENCIA", "OTROS ARCHIVOS")
function extractArea(ruta) {
  if (!ruta) return "Sin área";
  const primerSegmento = ruta.split(" / ")[0];
  return primerSegmento || "Sin área";
}

// Convierte la lista plana de Drive en un mapa de nodos + arma la jerarquia
function buildTree(items, rootId) {
  const nodes = {};
  for (const item of items) {
    nodes[item.id] = {
      id: item.id,
      name: item.name,
      mimeType: item.mimeType,
      parentId: item.parents ? item.parents[0] : rootId,
      modifiedTime: item.modifiedTime,
      createdTime: item.createdTime,
      md5Checksum: item.md5Checksum || null,
      size: Number(item.size) || 0,
      webViewLink: item.webViewLink || null,
      thumbnailLink: item.thumbnailLink || null,
      lastModifyingUser: formatearUsuario(
        item.lastModifyingUser?.displayName,
        item.lastModifyingUser?.emailAddress
      ),
      isFolder: item.mimeType === FOLDER_MIME,
      childFolderIds: [],
      files: [],
    };
  }

  for (const id in nodes) {
    const node = nodes[id];
    const parent = nodes[node.parentId];
    if (parent && node.isFolder) parent.childFolderIds.push(id);
  }

  for (const id in nodes) {
    const node = nodes[id];
    if (!node.isFolder) {
      const parent = nodes[node.parentId];
      if (parent) parent.files.push(node);
    }
  }

  return nodes;
}

// Devuelve { estado, detalle, tienePdf, tieneEditable, pdfCount, extensionesEditables }
// estado: completa | incompleta | vacia
//
// REGLA DE COMPLETITUD (cada editable necesita su propio PDF):
// - Cada archivo Word cuenta como 1 "editable" que necesita 1 PDF.
// - Cada archivo Excel cuenta como 1 "editable" que necesita 1 PDF.
// - DWG (+ su .bak) cuenta como UN SOLO editable que necesita al menos 1 PDF
//   (no importa cuántos .dwg/.bak haya, es el mismo plano).
// - RVT cuenta igual que DWG: un solo editable, necesita al menos 1 PDF.
// - PDFs requeridos = (# Word) + (# Excel) + (1 si hay DWG) + (1 si hay RVT).
// - Completa solo si pdfCount >= pdfsRequeridos Y pdfsRequeridos > 0.
function computeEstado(folderNode, override) {
  if (override?.forzada) {
    // Compatibilidad con marcas antiguas que solo tenían `forzada: true`
    // sin `estadoForzado` (todas eran "completa" en ese entonces).
    const estadoForzado = override.estadoForzado || "completa";

    if (estadoForzado === "incompleta") {
      return {
        estado: "incompleta",
        detalle: `Marcada manualmente como incompleta${override.motivo ? ` — ${override.motivo}` : ""}`,
        tienePdf: false,
        tieneEditable: true,
        pdfCount: folderNode.files.filter((f) => classifyFile(f.name) === "pdf").length,
        extensionesEditables: [],
        forzada: true,
        marcadoPor: override.marcadoPor || null,
        motivo: override.motivo || null,
        marcadoEn: override.marcadoEn || null,
        archivosNecesarios: 2,
        archivosCompletados: 1,
      };
    }

    return {
      estado: "completa",
      detalle: `Marcada manualmente como completa${override.motivo ? ` — ${override.motivo}` : ""}`,
      tienePdf: true,
      tieneEditable: true,
      pdfCount: folderNode.files.filter((f) => classifyFile(f.name) === "pdf").length,
      extensionesEditables: [],
      forzada: true,
      marcadoPor: override.marcadoPor || null,
      motivo: override.motivo || null,
      marcadoEn: override.marcadoEn || null,
      archivosNecesarios: 2,
      archivosCompletados: 2,
    };
  }

  if (folderNode.files.length === 0) {
    return {
      estado: "vacia",
      detalle: "Carpeta vacía — sin archivos",
      tienePdf: false,
      tieneEditable: false,
      pdfCount: 0,
      extensionesEditables: [],
      archivosNecesarios: 2,
      archivosCompletados: 0,
    };
  }

  const pdfFiles = folderNode.files.filter((f) => classifyFile(f.name) === "pdf");
  const wordFiles = folderNode.files.filter((f) => classifyFile(f.name) === "word");
  const excelFiles = folderNode.files.filter((f) => classifyFile(f.name) === "excel");
  const dwgFiles = folderNode.files.filter((f) => classifyFile(f.name) === "dwg");
  const rvtFiles = folderNode.files.filter((f) => classifyFile(f.name) === "rvt");
  const modeloFiles = folderNode.files.filter((f) => classifyFile(f.name) === "modelo");
  const respaldoFiles = folderNode.files.filter((f) => classifyFile(f.name) === "respaldo");
  const basuraFiles = folderNode.files.filter((f) => classifyFile(f.name) === "basura");
  const otrosFiles = folderNode.files.filter((f) => classifyFile(f.name) === "otro");

  const otrosExts = Array.from(
    new Set(otrosFiles.map((f) => getExt(f.name).replace(".", "").toUpperCase()))
  ).filter(Boolean);
  const otrosLabel = otrosExts.length > 0 ? `archivos ${otrosExts.join(", ")}` : "otros archivos";
  const tieneSoloRespaldo = respaldoFiles.length > 0 && otrosFiles.length === 0 && basuraFiles.length === 0;
  const soloBasuraYRespaldo =
    (respaldoFiles.length > 0 || basuraFiles.length > 0) && otrosFiles.length === 0 && !tieneSoloRespaldo;

  const tienePdf = pdfFiles.length > 0;
  const tieneWord = wordFiles.length > 0;
  const tieneExcel = excelFiles.length > 0;
  const tieneDwg = dwgFiles.length > 0;
  const tieneRvt = rvtFiles.length > 0;
  const tieneModelo = modeloFiles.length > 0;
  const tieneEditable = tieneWord || tieneExcel || tieneDwg || tieneRvt || tieneModelo;

  // Cuántos PDFs hacen falta en total: 1 por cada Word, 1 por cada Excel,
  // 1 si hay DWG original (el .bak NO cuenta, es solo su respaldo), 1 si hay RVT,
  // 1 si hay algún otro modelo/cálculo editable (S2K, MCDX, MSH, XSDM, FDB).
  const pdfsRequeridos =
    wordFiles.length + excelFiles.length + (tieneDwg ? 1 : 0) + (tieneRvt ? 1 : 0) + (tieneModelo ? 1 : 0);

  // Cuántas "unidades editables" distintas hay (word cuenta cada archivo, dwg/rvt/modelo cuentan como 1 aunque tengan varios archivos)
  const unidadesEditables =
    wordFiles.length + excelFiles.length + (tieneDwg ? 1 : 0) + (tieneRvt ? 1 : 0) + (tieneModelo ? 1 : 0);

  // --- Medida GRANULAR a nivel de archivo (no de carpeta completa) ---
  // Para que el % de avance se mueva gradualmente en vez de saltar de golpe
  // cuando falta o sobra UN solo archivo. Los editables siempre cuentan como
  // "cumplidos" (si se contaron es porque existen); los PDFs cuentan hasta el
  // máximo que hace falta (no se premia de más por tener PDFs de sobra).
  // Si no hay ningún editable reconocido, se asume el mínimo esperado (1
  // editable + 1 PDF) como vara de medir, para no dejar la carpeta fuera del cálculo.
  const archivosNecesarios = tieneEditable ? unidadesEditables * 2 : 2;
  const archivosCompletados = tieneEditable
    ? unidadesEditables + Math.min(pdfFiles.length, pdfsRequeridos)
    : tienePdf
    ? 1
    : 0;

  // Arma el texto "Word", "Word y Excel", "Word, Excel y DWG", etc. según lo que haya
  const nombresList = [];
  if (tieneWord) nombresList.push(wordFiles.length > 1 ? `${wordFiles.length} Word` : "Word");
  if (tieneExcel) nombresList.push(excelFiles.length > 1 ? `${excelFiles.length} Excel` : "Excel");
  if (tieneDwg) nombresList.push("DWG");
  if (tieneRvt) nombresList.push("RVT");
  if (tieneModelo) nombresList.push(getExt(modeloFiles[0].name).replace(".", "").toUpperCase());
  let nombresEditables = "";
  if (nombresList.length === 1) nombresEditables = nombresList[0];
  else if (nombresList.length > 1) {
    nombresEditables = nombresList.slice(0, -1).join(", ") + " y " + nombresList[nombresList.length - 1];
  }

  const extensionesEditables = Array.from(
    new Set([
      ...(tieneWord ? [getExt(wordFiles[0].name)] : []),
      ...(tieneExcel ? [getExt(excelFiles[0].name)] : []),
      ...(tieneDwg ? [getExt(dwgFiles[0].name)] : []),
      ...(tieneRvt ? [".rvt"] : []),
      ...(tieneModelo ? [getExt(modeloFiles[0].name)] : []),
    ])
  );

  if (tieneEditable && pdfsRequeridos > 0 && pdfFiles.length >= pdfsRequeridos) {
    return {
      estado: "completa",
      detalle: `Completa — ${pdfFiles.length} PDF y ${nombresEditables}`,
      tienePdf,
      tieneEditable,
      pdfCount: pdfFiles.length,
      extensionesEditables,
      archivosNecesarios,
      archivosCompletados,
    };
  }

  if (tienePdf && !tieneEditable) {
    return {
      estado: "incompleta",
      detalle: `Falta Word, Excel, DWG, RVT u otro modelo — solo tiene ${pdfFiles.length} PDF`,
      tienePdf,
      tieneEditable,
      pdfCount: pdfFiles.length,
      extensionesEditables,
      archivosNecesarios,
      archivosCompletados,
    };
  }

  if (tieneEditable) {
    // Tiene editable(s) pero le faltan PDFs (0, o menos de los que hacen falta)
    const faltan = pdfsRequeridos - pdfFiles.length;
    const detalleFaltan =
      pdfFiles.length === 0
        ? `Falta${pdfsRequeridos > 1 ? "n" : ""} ${pdfsRequeridos} PDF${pdfsRequeridos > 1 ? "s" : ""} — solo tiene ${nombresEditables}`
        : `Faltan ${faltan} PDF${faltan > 1 ? "s" : ""} — tiene ${pdfFiles.length} de ${pdfsRequeridos} necesarios (${nombresEditables})`;
    return {
      estado: "incompleta",
      detalle: detalleFaltan,
      tienePdf,
      tieneEditable,
      pdfCount: pdfFiles.length,
      extensionesEditables,
      archivosNecesarios,
      archivosCompletados,
    };
  }

  // hay archivos, pero ninguno es PDF ni editable reconocido (ej. imagenes, ini, archivos basura, etc.)
  let mensajeOtro;
  if (tieneSoloRespaldo) {
    mensajeOtro = `Falta el archivo original (DWG/RVT/modelo) — solo tiene el respaldo (.bak)`;
  } else if (soloBasuraYRespaldo) {
    const partesBasura = [];
    if (basuraFiles.length > 0) partesBasura.push(`${basuraFiles.length} archivo${basuraFiles.length > 1 ? "s" : ""} basura`);
    if (respaldoFiles.length > 0) partesBasura.push(`${respaldoFiles.length} respaldo${respaldoFiles.length > 1 ? "s" : ""}`);
    mensajeOtro = `Falta PDF y el archivo original — solo tiene ${partesBasura.join(" y ")}`;
  } else {
    mensajeOtro = `Falta PDF y Word/Excel/DWG/RVT — solo tiene ${otrosLabel}${
      respaldoFiles.length > 0 ? " + respaldo(s) .bak" : ""
    }${basuraFiles.length > 0 ? " + archivo(s) basura" : ""}`;
  }
  return {
    estado: "incompleta",
    detalle: mensajeOtro,
    tienePdf,
    tieneEditable,
    pdfCount: 0,
    extensionesEditables,
    archivosNecesarios,
    archivosCompletados,
  };
}

// Algunos usuarios, en vez de mezclar el editable y su PDF dentro de la MISMA
// carpeta final, crean una carpeta padre con DOS carpetas hermanas adentro:
// una para el editable (nombrada algo como "EDITABLE", "DIGITAL") y otra para
// el PDF (nombrada algo como "PDF", "IMPRIMIR", "DOCUMENTOS PDF"). En ese caso,
// ninguna de las dos por separado cumple la regla normal (una tiene editable
// sin PDF, la otra PDF sin editable) — hay que evaluarlas juntas, como si
// fueran una sola carpeta con todos esos archivos adentro.
const PATRON_CARPETA_EDITABLE = /(editable|digital)/i;
const PATRON_CARPETA_PDF = /(pdf|imprimir|documento)/i;

function detectarCombosEditablePdf(nodes) {
  const resultadoPorId = {}; // id de carpeta final -> resultado combinado de computeEstado
  for (const id in nodes) {
    const node = nodes[id];
    if (!node.isFolder) continue;

    const hijosFinales = node.childFolderIds
      .map((cid) => nodes[cid])
      .filter((h) => h && h.isFolder && h.childFolderIds.length === 0);
    if (hijosFinales.length < 2) continue;

    const hijoEditable = hijosFinales.find(
      (h) => PATRON_CARPETA_EDITABLE.test(h.name) && !PATRON_CARPETA_PDF.test(h.name)
    );
    const hijoPdf = hijosFinales.find(
      (h) => PATRON_CARPETA_PDF.test(h.name) && !PATRON_CARPETA_EDITABLE.test(h.name)
    );
    if (!hijoEditable || !hijoPdf || hijoEditable.id === hijoPdf.id) continue;

    const archivosCombinados = [...hijoEditable.files, ...hijoPdf.files];
    const resultado = computeEstado({ files: archivosCombinados }, null);
    resultadoPorId[hijoEditable.id] = { ...resultado, detalle: `${resultado.detalle} (junto con "${hijoPdf.name}")` };
    resultadoPorId[hijoPdf.id] = { ...resultado, detalle: `${resultado.detalle} (junto con "${hijoEditable.name}")` };
  }
  return resultadoPorId;
}

// Firestore NO acepta más de 500 operaciones en un solo lote. Si se escribían
// más (ej. la primera sync tras agregar campos nuevos reescribe todas las
// carpetas) el commit fallaba entero y el dashboard se quedaba con datos viejos
// (carpetas "vacías" que ya tenían archivos). Este lote parte las operaciones
// en varios lotes de 400 y los confirma EN ORDEN (la última operación — el
// snapshot — solo se guarda si todas las anteriores salieron bien).
function crearLoteEscritura(db) {
  const lotes = [];
  let actual = db.batch();
  let n = 0;
  const siguiente = () => {
    if (n >= 400) {
      lotes.push(actual);
      actual = db.batch();
      n = 0;
    }
  };
  return {
    set(ref, data, opciones) {
      siguiente();
      if (opciones) actual.set(ref, data, opciones);
      else actual.set(ref, data);
      n++;
    },
    delete(ref) {
      siguiente();
      actual.delete(ref);
      n++;
    },
    async commit() {
      if (n > 0) lotes.push(actual);
      for (const l of lotes) await l.commit();
    },
  };
}

export async function runSync() {
  const rootId = process.env.DRIVE_ROOT_FOLDER_ID;
  const t0 = Date.now();
  const items = await scanDriveTree(rootId);
  const nodes = buildTree(items, rootId);

  // --- DIAGNÓSTICO (temporal): qué carpeta raíz lee la sync y qué ve en 4.8.1 ---
  try {
    const corto = (id) => (id ? `${String(id).slice(0, 6)}…${String(id).slice(-6)}` : "?");
    let nombreRaiz = "?";
    try {
      const r = await getDriveClient().files.get({ fileId: rootId, fields: "id,name", supportsAllDrives: true });
      nombreRaiz = r.data.name;
    } catch (e) {
      nombreRaiz = `(no se pudo leer: ${String((e && e.message) || e).slice(0, 80)})`;
    }
    const nCarpetas = Object.values(nodes).filter((n) => n.isFolder).length;
    console.log(`[diag] raíz leída: "${nombreRaiz}" (${corto(rootId)}) · ${items.length} items · ${nCarpetas} carpetas`);
    for (const n of Object.values(nodes)) {
      if (n.isFolder && /^4\.8\.1/.test(n.name)) {
        console.log(`[diag] carpeta "${n.name}" (${corto(n.id)}) ruta="${buildPath(n.id, nodes, rootId)}" archivos=${n.files.length}: ${n.files.map((f) => f.name).join(" | ").slice(0, 300)}`);
      }
    }
  } catch (e) {
    console.log("[diag] falló el diagnóstico:", String((e && e.message) || e).slice(0, 120));
  }

  // --- Detectar pares de carpetas "editable" + "pdf" separadas ---
  const combosEditablePdf = detectarCombosEditablePdf(nodes);

  // --- Cargar snapshot anterior ---
  const snapRef = adminDb.collection("_meta").doc("snapshot");
  const snapDoc = await snapRef.get();
  const prev = snapDoc.exists ? snapDoc.data().nodes || {} : {};

  // --- Cargar carpetas marcadas manualmente como completas (excepciones) ---
  // Esto vive en una colección aparte para no perderse cada vez que se
  // recalculan las carpetas en cada sync.
  const overridesSnap = await adminDb.collection("carpetasForzadas").get();
  const overrides = {};
  for (const d of overridesSnap.docs) {
    overrides[d.id] = d.data();
  }

  const eventos = [];
  const now = FieldValue.serverTimestamp();

  // Hora de la sincronización anterior (para saber qué fechas de Drive son "recientes")
  let ultimaSync = null;
  if (snapDoc.exists) {
    const u = snapDoc.data().updatedAt;
    ultimaSync = u && u.toDate ? u.toDate() : null;
  }
  // Hora REAL del cambio. Antes todos los eventos quedaban con la hora de la
  // sincronización. Ahora, para subidas, copias, reemplazos y carpetas creadas,
  // se usa la hora que guarda Drive — siempre que caiga entre la sincronización
  // anterior y ahora (si no, se usa la hora de la sincronización).
  function horaReal(iso) {
    const d = iso ? new Date(iso) : null;
    if (!d || isNaN(d.getTime()) || !ultimaSync) return now;
    const t = d.getTime();
    if (t > Date.now() + 60000) return now;
    if (t < ultimaSync.getTime() - 60000) return now;
    return d;
  }

  // Drive Activity entrega a la persona como "people/123456"; con el mapa
  // armado desde los propios archivos se traduce a "Nombre (correo)".
  const mapaPersonas = new Map();
  for (const it of items) {
    for (const u of [it.lastModifyingUser, it.sharingUser, ...(it.owners || [])]) {
      if (u && u.permissionId && (u.displayName || u.emailAddress)) {
        mapaPersonas.set(String(u.permissionId), formatearUsuario(u.displayName, u.emailAddress));
      }
    }
  }
  function resolverActor(a) {
    if (!a) return null;
    const m = /^people\/(\d+)$/.exec(a);
    if (!m) return a;
    return mapaPersonas.get(m[1]) || null;
  }

  // Personas con acceso a las carpetas principales → traduce "people/123" a nombre y correo
  try {
    const idsPersonas = [rootId, ...Object.values(nodes).filter((n) => n.isFolder && n.parentId === rootId).map((n) => n.id)].slice(0, 12);
    const personas = await getPersonasConAcceso(idsPersonas);
    for (const [k, v] of personas) if (!mapaPersonas.has(k)) mapaPersonas.set(k, v);
    console.log(`[sync] personas con acceso identificadas: ${mapaPersonas.size}`);
  } catch (err) {
    console.log("[sync] no se pudo leer la lista de personas:", String((err && err.message) || err).slice(0, 120));
  }

  // Quién borró/movió: se consulta en paralelo (8 a la vez) y con tope de tiempo
  const actoresCache = new Map();
  async function precargarActores(ids) {
    const lista = ids.slice(0, 80);
    let i = 0;
    async function worker() {
      while (i < lista.length) {
        if (Date.now() - t0 > 6000) return;
        const id = lista[i++];
        actoresCache.set(id, resolverActor(await getUltimoActorDeItem(id)));
      }
    }
    await Promise.all(Array.from({ length: 8 }, worker));
  }
  {
    const idsConsulta = Object.keys(prev).filter(
      (id) => !nodes[id] || (nodes[id] && prev[id].parentId !== nodes[id].parentId)
    );
    if (idsConsulta.length > 0) await precargarActores(idsConsulta);
  }

  // --- Detectar carpetas nuevas / movidas ---
  for (const id in nodes) {
    const node = nodes[id];
    if (!node.isFolder) continue;
    const before = prev[id];
    if (!before) {
      eventos.push({
        tipo: "carpeta_creada",
        itemId: id,
        item: node.name,
        ruta: buildPath(id, nodes, rootId),
        usuario: node.lastModifyingUser,
        timestamp: horaReal(node.createdTime),
      });
    } else if (before.parentId !== node.parentId) {
      eventos.push({
        tipo: "carpeta_movida",
        itemId: id,
        item: node.name,
        ruta: buildPath(node.parentId, nodes, rootId),
        desde: before.path ? before.path.split(" / ").slice(0, -1).join(" / ") : "",
        usuario: actoresCache.get(id) || "No identificado",
        ultimoModificador: node.lastModifyingUser && node.lastModifyingUser !== "Desconocido" ? node.lastModifyingUser : null,
        timestamp: now,
      });
    }
  }

  // --- Detectar carpetas borradas ---
  const idsCarpetasBorradas = [];
  for (const id in prev) {
    if (prev[id].isFolder && !nodes[id]) {
      idsCarpetasBorradas.push(id);
      const actor = actoresCache.get(id) || null;
      const usuario = actor || "No identificado";
      eventos.push({
        tipo: "carpeta_borrada",
        itemId: id,
        item: prev[id].name,
        ruta: prev[id].path || prev[id].name,
        usuario,
        ultimoModificador: prev[id].lastModifyingUser && prev[id].lastModifyingUser !== "Desconocido" ? prev[id].lastModifyingUser : null,
        timestamp: now,
      });
    }
  }

  // Archivos que YA existían en la sincronización anterior, por contenido (md5): sirve para detectar copias
  const originalesPorMd5 = new Map();
  for (const id in nodes) {
    const n = nodes[id];
    if (n.isFolder || !n.md5Checksum || !prev[id]) continue;
    if (!originalesPorMd5.has(n.md5Checksum)) originalesPorMd5.set(n.md5Checksum, id);
  }

  // --- Detectar archivos nuevos / copiados / reemplazados / movidos ---
  for (const id in nodes) {
    const node = nodes[id];
    if (node.isFolder) continue;
    const before = prev[id];
    if (!before) {
      const idOriginal = node.md5Checksum ? originalesPorMd5.get(node.md5Checksum) : null;
      if (idOriginal && idOriginal !== id && nodes[idOriginal]) {
        eventos.push({
          tipo: "archivo_copiado",
          itemId: id,
          item: node.name,
          ruta: buildPath(node.parentId, nodes, rootId),
          desde: buildPath(nodes[idOriginal].parentId, nodes, rootId),
          itemOriginal: nodes[idOriginal].name,
          usuario: node.lastModifyingUser,
          thumbnailLink: node.thumbnailLink || null,
          timestamp: horaReal(node.createdTime),
        });
        continue;
      }
      eventos.push({
        tipo: "archivo_subido",
        itemId: id,
        item: node.name,
        ruta: buildPath(node.parentId, nodes, rootId),
        usuario: node.lastModifyingUser,
        thumbnailLink: node.thumbnailLink || null,
        timestamp: horaReal(node.createdTime),
      });
    } else {
      if (before.md5Checksum && before.md5Checksum !== node.md5Checksum) {
        eventos.push({
          tipo: "archivo_reemplazado",
          itemId: id,
          item: node.name,
          ruta: buildPath(node.parentId, nodes, rootId),
          usuario: node.lastModifyingUser,
          thumbnailLink: node.thumbnailLink || null,
          timestamp: horaReal(node.modifiedTime),
        });
      }
      // Mismo archivo, otra carpeta → lo movieron
      if (before.parentId && before.parentId !== node.parentId) {
        eventos.push({
          tipo: "archivo_movido",
          itemId: id,
          item: node.name,
          ruta: buildPath(node.parentId, nodes, rootId),
          desde: before.path || "",
          usuario: actoresCache.get(id) || "No identificado",
          ultimoModificador: node.lastModifyingUser && node.lastModifyingUser !== "Desconocido" ? node.lastModifyingUser : null,
          thumbnailLink: node.thumbnailLink || null,
          timestamp: now,
        });
      }
    }
  }

  // --- Detectar archivos borrados ---
  for (const id in prev) {
    if (!prev[id].isFolder && !nodes[id]) {
      const actor = actoresCache.get(id) || null;
      const usuario = actor || "No identificado";
      eventos.push({
        tipo: "archivo_borrado",
        itemId: id,
        item: prev[id].name,
        ruta: prev[id].path || prev[id].name,
        usuario,
        ultimoModificador: prev[id].lastModifyingUser && prev[id].lastModifyingUser !== "Desconocido" ? prev[id].lastModifyingUser : null,
        timestamp: now,
      });
    }
  }

  // --- Hora y autor REALES desde el historial de Drive (Drive Activity) ---
  // Cada evento se empareja con su acción en el historial de Drive y toma de
  // ahí la hora exacta (también borrados y movimientos). Si algo falla, los
  // eventos quedan como estaban.
  if (ultimaSync && eventos.length > 0) {
    try {
      const restante = 8500 - (Date.now() - t0);
      if (restante > 2500) {
        const carpetasConsulta = [rootId, ...Object.values(nodes).filter((n) => n.isFolder && n.parentId === rootId).map((n) => n.id)];
        const acts = await getActividadDrive(carpetasConsulta, new Date(ultimaSync.getTime() - 5 * 60000), Math.min(5000, restante - 1500));
        const TIPOS_ACCION = {
          archivo_subido: ["create"], archivo_copiado: ["create"], carpeta_creada: ["create"],
          archivo_reemplazado: ["edit"],
          archivo_borrado: ["delete"], carpeta_borrada: ["delete"],
          archivo_movido: ["move"], carpeta_movida: ["move"],
        };
        let emparejados = 0;
        for (const ev of eventos) {
          const kinds = TIPOS_ACCION[ev.tipo];
          if (!kinds || !ev.itemId) continue;
          const cand = acts
            .filter((a) => a.id === ev.itemId && kinds.includes(a.tipo))
            .sort((a, b) => b.time - a.time)[0];
          if (!cand) continue;
          ev.timestamp = cand.time;
          emparejados++;
          const actor = resolverActor(cand.personName);
          const esBorradoOMovido = /borrad|movid/.test(ev.tipo);
          if (actor && (esBorradoOMovido || /^(Desconocido|No identificado)/.test(String(ev.usuario || "")))) ev.usuario = actor;
          if (!actor && esBorradoOMovido) {
            ev.actorCrudo = cand.personName || cand.actorTipo || null;
            console.log(`[sync] sin identificar quién ${ev.tipo}: ${ev.item} (Drive entregó: ${cand.personName || cand.actorTipo})`);
          }
        }
        console.log(`[sync] historial de Drive: ${acts.length} acciones leídas, ${emparejados} de ${eventos.length} eventos con hora real`);
      }
    } catch (err) {
      console.log("[sync] historial de Drive no disponible:", String((err && err.message) || err).slice(0, 160));
    }
  }

  // --- Escribir eventos en el log de auditoria ---
  const batch = crearLoteEscritura(adminDb); // Firestore admite máx. 500 operaciones por lote: se parte solo
  for (const evento of eventos) {
    const ref = adminDb.collection("eventos").doc();
    batch.set(ref, evento);
  }

  // --- Eliminar del visualizador cualquier carpeta que ya no exista en Drive ---
  // IMPORTANTE: esto NO se basa solo en comparar contra el snapshot anterior
  // (eso falla si la carpeta ya se había borrado en un sync viejo, antes de
  // que existiera esta limpieza — quedaba huérfana para siempre). En su lugar,
  // se compara la colección "carpetas" completa contra las carpetas finales
  // que existen AHORA MISMO en Drive, y se borra cualquier doc que sobre.
  const idsFinalesActuales = new Set();
  for (const id in nodes) {
    const node = nodes[id];
    if (node.isFolder && node.childFolderIds.length === 0) {
      idsFinalesActuales.add(id);
    }
  }
  // AHORRO DE LECTURAS: en vez de leer todas las carpetas en cada sync, se lee UN solo
  // documento de caché ("_meta/cacheSync") con la huella de cada carpeta. Solo la primera
  // vez (o si ese documento no existe) se leen todas para crearlo.
  const cacheRef = adminDb.collection("_meta").doc("cacheSync");
  const cacheDoc = await cacheRef.get();
  const huellasCarpetas = new Map(); // id -> huella corta del contenido ya guardado
  if (cacheDoc.exists && cacheDoc.data().v === 1) {
    for (const [k, h] of Object.entries(cacheDoc.data().huellas || {})) huellasCarpetas.set(k, h);
    console.log(`[sync] caché leída (1 lectura): ${huellasCarpetas.size} carpetas`);
  } else {
    const carpetasExistentesSnap = await adminDb.collection("carpetas").get();
    for (const doc of carpetasExistentesSnap.docs) {
      const { actualizadoEn, ...resto } = doc.data();
      huellasCarpetas.set(doc.id, huellaCorta(resto));
    }
    console.log(`[sync] sin caché: se leyeron ${carpetasExistentesSnap.size} carpetas para crearla`);
  }
  let carpetasOmitidas = 0;
  const nuevasHuellas = {};
  let huerfanasBorradas = 0;
  for (const idCarpeta of huellasCarpetas.keys()) {
    if (!idsFinalesActuales.has(idCarpeta)) {
      batch.delete(adminDb.collection("carpetas").doc(idCarpeta));
      huerfanasBorradas++;
    }
  }

  // --- Escribir estado de cada carpeta final (hoja) ---
  let completas = 0,
    incompletas = 0,
    vacias = 0,
    totalFinales = 0,
    totalArchivosNecesarios = 0,
    totalArchivosCompletados = 0;

  for (const id in nodes) {
    const node = nodes[id];
    if (!node.isFolder) continue;
    const esFinal = node.childFolderIds.length === 0;
    if (!esFinal) continue;

    totalFinales++;
    const ruta = buildPath(id, nodes, rootId);
    // Prioridad: marca manual (override) > combo de carpetas editable+pdf hermanas > cálculo individual normal
    const resultadoEstado = overrides[id]?.forzada
      ? computeEstado(node, overrides[id])
      : combosEditablePdf[id] || computeEstado(node, null);
    const {
      estado,
      detalle,
      tienePdf,
      tieneEditable,
      pdfCount,
      extensionesEditables,
      forzada,
      marcadoPor,
      motivo,
      marcadoEn,
      archivosNecesarios,
      archivosCompletados,
    } = resultadoEstado;
    const area = extractArea(ruta);

    if (estado === "completa") completas++;
    if (estado === "incompleta") incompletas++;
    if (estado === "vacia") vacias++;
    totalArchivosNecesarios += archivosNecesarios || 0;
    totalArchivosCompletados += archivosCompletados || 0;

    const ref = adminDb.collection("carpetas").doc(id);
    const datosCarpeta = {
      nombre: node.name,
      ruta,
      area,
      estado,
      detalle,
      tienePdf,
      tieneEditable,
      pdfCount,
      extensionesEditables,
      forzada: !!forzada,
      marcadoPor: marcadoPor || null,
      motivo: motivo || null,
      marcadoEn: marcadoEn || null,
      archivosNecesarios: archivosNecesarios || 0,
      archivosCompletados: archivosCompletados || 0,
      archivos: node.files.map((f) => ({
        id: f.id, // necesario para medir los PDFs (lista de planos)
        nombre: f.name,
        tipo: classifyFile(f.name),
        modificadoPor: f.lastModifyingUser,
        modificadoEn: f.modifiedTime,
        link: f.webViewLink,
        size: f.size ? Number(f.size) : null,
      })),
    };
    // Si el contenido es idéntico a lo ya guardado, no se escribe (ahorra cuota).
    const hNueva = huellaCorta(datosCarpeta);
    if (hNueva !== null) nuevasHuellas[id] = hNueva;
    if (hNueva !== null && huellasCarpetas.get(id) === hNueva) {
      carpetasOmitidas++;
    } else {
      batch.set(ref, { ...datosCarpeta, actualizadoEn: now });
    }
  }

  const pctArchivos =
    totalArchivosNecesarios > 0 ? Math.round((totalArchivosCompletados / totalArchivosNecesarios) * 100) : 0;

  batch.set(adminDb.collection("_meta").doc("resumen"), {
    totalFinales,
    completas,
    incompletas,
    vacias,
    faltantes: incompletas + vacias,
    totalArchivosNecesarios,
    totalArchivosCompletados,
    pctArchivos,
    ultimaSync: now,
  });

  // --- Guardar punto de historial para el grafico de tendencia ---
  // Un documento por dia (id = fecha YYYY-MM-DD), se sobreescribe si hay
  // varios syncs el mismo dia, para no acumular puntos de mas.
  const fechaHoy = fechaLimaISO(new Date());
  const pctHoy = totalFinales > 0 ? Math.round((completas / totalFinales) * 100) : 0;
  batch.set(adminDb.collection("historial").doc(fechaHoy), {
    fecha: fechaHoy,
    totalFinales,
    completas,
    incompletas,
    vacias,
    pct: pctHoy,
    timestamp: now,
  });

  // --- Guardar contador AGREGADO de actividad por dia (para el mapa de calor) ---
  // IMPORTANTE: esto existe para evitar que el dashboard tenga que leer cientos
  // de documentos individuales de "eventos" cada vez que alguien abre la pagina
  // (eso fue lo que agoto la cuota gratuita de lecturas de Firestore). En vez de
  // eso, se guarda UN SOLO documento con un contador por dia y por tipo de evento,
  // y el dashboard lee ese unico documento sin importar cuantos eventos haya.
  // Cada evento se cuenta en el día (hora de Lima) en que REALMENTE ocurrió.
  const conteoPorDiaTipo = {}; // { "2026-10-29": { archivo_subido: 3 } }
  for (const evento of eventos) {
    const dia = evento.timestamp instanceof Date ? fechaLimaISO(evento.timestamp) : fechaHoy;
    if (!conteoPorDiaTipo[dia]) conteoPorDiaTipo[dia] = {};
    conteoPorDiaTipo[dia][evento.tipo] = (conteoPorDiaTipo[dia][evento.tipo] || 0) + 1;
  }
  if (Object.keys(conteoPorDiaTipo).length > 0) {
    // OJO: tiene que ser un objeto REALMENTE anidado ({ "2026-08-21": { subido: N } }),
    // no una clave con punto en el nombre ({ "2026-08-21.subido": N }) — esto último
    // creaba un campo suelto llamado literalmente "2026-08-21.subido" en vez de
    // guardar "subido" DENTRO de "2026-08-21", y el dashboard nunca lo encontraba.
    const actividadUpdate = {};
    for (const [dia, porTipo] of Object.entries(conteoPorDiaTipo)) {
      actividadUpdate[dia] = {};
      for (const [tipo, cantidad] of Object.entries(porTipo)) {
        actividadUpdate[dia][tipo] = FieldValue.increment(cantidad);
      }
    }
    batch.set(adminDb.collection("_meta").doc("actividadPorDia"), actividadUpdate, { merge: true });
  }

  // --- Guardar snapshot para la proxima comparacion ---
  const snapshotToSave = {};
  for (const id in nodes) {
    snapshotToSave[id] = {
      name: nodes[id].name,
      isFolder: nodes[id].isFolder,
      parentId: nodes[id].parentId,
      md5Checksum: nodes[id].md5Checksum,
      lastModifyingUser: nodes[id].lastModifyingUser,
      path: buildPath(nodes[id].isFolder ? id : nodes[id].parentId, nodes, rootId),
    };
  }
  batch.set(snapRef, { nodes: snapshotToSave, updatedAt: now });

  console.log(`[sync] escrituras omitidas por no haber cambios: ${carpetasOmitidas} carpetas`);
  await batch.commit();
  // La caché se guarda SOLO después de que todo lo demás se guardó bien.
  try {
    await cacheRef.set({ v: 1, huellas: nuevasHuellas, actualizadoEn: now });
  } catch (e) {
    console.error("[sync] no se pudo guardar la caché:", e.message || e);
  }

  return { eventos: eventos.length, totalFinales, completas, incompletas, vacias };
}
