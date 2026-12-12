// Lógica compartida de notasWebApp. Funciona en el navegador y en Node 18+,
// sin dependencias: lee .xlsx con el descompresor nativo, arma la ficha de
// cada estudiante (igual que la hoja "Ficha" del Excel) y la cifra.
//
// Cifrado: PBKDF2-SHA256("cédula|correo", sal) -> 512 bits. Los primeros 256
// son la clave AES-256-GCM; SHA-256 de los últimos 256 es el id del registro.

export const ITERACIONES = 250_000;
const FILA_INICIO = 9;
const FILA_FIN = 108;
// Puntos máximos del desglose del semestral. Se pueden cambiar en actualizar.html
// (o con --parte1=, --parte2=, --parte3= y --taller= en el script de terminal).
export const SEMESTRAL_PREDETERMINADO = { parte1: 30, parte2: 10, parte3: 60, taller: 3 };

/** Completa y valida los máximos del semestral; lanza un error si alguno no es válido. */
export function maximosSemestral(valores = {}) {
  const m = { ...SEMESTRAL_PREDETERMINADO };
  for (const clave of Object.keys(m)) {
    const v = valores[clave];
    if (v === undefined || v === null || v === "") continue;
    const n = Number(String(v).replace(",", "."));
    const nombre = clave === "taller" ? "del taller" : `de la ${clave.replace("parte", "Parte ")}`;
    if (!Number.isFinite(n) || n < 0) throw new Error(`Los puntos máximos ${nombre} deben ser un número mayor o igual a 0.`);
    m[clave] = n;
  }
  return m;
}

// ------------------------------------------------------------ normalización
export function normalizarCedula(texto) {
  return String(texto ?? "").trim().toUpperCase().split(/[\s-]+/).filter(Boolean)
    .map((p) => (/^\d+$/.test(p) ? p.replace(/^0+/, "") || "0" : p))
    .join("-");
}

export function normalizarCorreo(texto) {
  let c = String(texto ?? "").trim().toLowerCase();
  if (c && !c.includes("@")) c += "@utp.ac.pa";
  return c;
}

// ------------------------------------------------------------------ cifrado
const enc = new TextEncoder();
const aB64 = (bytes) => {
  let s = "";
  for (const b of new Uint8Array(bytes)) s += String.fromCharCode(b);
  return btoa(s);
};
const deB64 = (b64) => Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
const aHex = (buf) => Array.from(new Uint8Array(buf), (b) => b.toString(16).padStart(2, "0")).join("");

async function derivar(cedula, correo, sal, iteraciones) {
  const secreto = enc.encode(normalizarCedula(cedula) + "|" + normalizarCorreo(correo));
  const base = await crypto.subtle.importKey("raw", secreto, "PBKDF2", false, ["deriveBits"]);
  const bits = await crypto.subtle.deriveBits(
    { name: "PBKDF2", hash: "SHA-256", salt: sal, iterations: iteraciones }, base, 512);
  const id = aHex(await crypto.subtle.digest("SHA-256", bits.slice(32))).slice(0, 32);
  return { clave: bits.slice(0, 32), id };
}

export async function buscarFicha(datos, cedula, correo) {
  const { clave, id } = await derivar(cedula, correo, deB64(datos.kdf.sal), datos.kdf.iteraciones);
  const registro = datos.registros[id];
  if (!registro) return null;
  const k = await crypto.subtle.importKey("raw", clave, "AES-GCM", false, ["decrypt"]);
  const plano = await crypto.subtle.decrypt({ name: "AES-GCM", iv: deB64(registro.iv) }, k, deB64(registro.datos));
  return JSON.parse(new TextDecoder().decode(plano));
}

export async function cifrarFichas(curso, fichas, alAvanzar = () => {}) {
  const sal = crypto.getRandomValues(new Uint8Array(16));
  const registros = {};
  let hechas = 0;
  for (const { cedula, correo, ficha } of fichas) {
    const { clave, id } = await derivar(cedula, correo, sal, ITERACIONES);
    const k = await crypto.subtle.importKey("raw", clave, "AES-GCM", false, ["encrypt"]);
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const cifrado = await crypto.subtle.encrypt({ name: "AES-GCM", iv }, k, enc.encode(JSON.stringify(ficha)));
    registros[id] = { iv: aB64(iv), datos: aB64(cifrado) };
    alAvanzar(++hechas, fichas.length);
  }
  const ordenados = Object.fromEntries(Object.entries(registros).sort(([a], [b]) => a.localeCompare(b)));
  return {
    version: 1,
    curso,
    actualizado: new Date().toISOString().slice(0, 16) + "Z",
    kdf: { algoritmo: "PBKDF2-SHA256", iteraciones: ITERACIONES, sal: aB64(sal) },
    registros: ordenados,
  };
}

// ------------------------------------------------------------- lector .xlsx
async function descomprimir(bytes, metodo) {
  if (metodo === 0) return bytes;
  if (metodo !== 8) throw new Error("Compresión no soportada en el Excel.");
  const flujo = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(flujo).arrayBuffer());
}

async function leerZip(buffer) {
  const b = new Uint8Array(buffer);
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  let fin = -1;
  for (let i = b.length - 22; i >= Math.max(0, b.length - 65557); i--) {
    if (v.getUint32(i, true) === 0x06054b50) { fin = i; break; }
  }
  if (fin < 0) throw new Error("El archivo no es un Excel (.xlsx) válido.");
  const total = v.getUint16(fin + 10, true);
  let p = v.getUint32(fin + 16, true);
  const archivos = {};
  const dec = new TextDecoder();
  for (let n = 0; n < total; n++) {
    if (v.getUint32(p, true) !== 0x02014b50) throw new Error("Excel dañado.");
    const metodo = v.getUint16(p + 10, true);
    const tamComp = v.getUint32(p + 20, true);
    const lnNombre = v.getUint16(p + 28, true);
    const lnExtra = v.getUint16(p + 30, true);
    const lnComent = v.getUint16(p + 32, true);
    const local = v.getUint32(p + 42, true);
    const nombre = dec.decode(b.subarray(p + 46, p + 46 + lnNombre));
    const inicio = local + 30 + v.getUint16(local + 26, true) + v.getUint16(local + 28, true);
    archivos[nombre] = { metodo, datos: b.subarray(inicio, inicio + tamComp) };
    p += 46 + lnNombre + lnExtra + lnComent;
  }
  return {
    async texto(nombre) {
      const a = archivos[nombre];
      return a ? dec.decode(await descomprimir(a.datos, a.metodo)) : null;
    },
  };
}

const ENTIDADES = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
const xmlTexto = (s) => s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e) =>
  e[0] === "#" ? String.fromCodePoint(e[1].toLowerCase() === "x" ? parseInt(e.slice(2), 16) : +e.slice(1))
    : ENTIDADES[e] ?? m);
const atributo = (attrs, nombre) => (attrs.match(new RegExp(`\\b${nombre}="([^"]*)"`)) || [])[1];
const textosT = (xml) => [...xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, "").matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)]
  .map((m) => xmlTexto(m[1])).join("");

export function columna(letras) {
  let n = 0;
  for (const ch of letras) n = n * 26 + ch.charCodeAt(0) - 64;
  return n;
}

/** Devuelve { hojas: { nombre: Hoja } }, Hoja.valor(fila, col) con valores ya calculados. */
export async function leerExcel(buffer) {
  const zip = await leerZip(buffer);
  const libro = await zip.texto("xl/workbook.xml");
  const rels = await zip.texto("xl/_rels/workbook.xml.rels");
  if (!libro || !rels) throw new Error("El archivo no es un Excel (.xlsx) válido.");
  const destinos = {};
  for (const [, attrs] of rels.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
    destinos[atributo(attrs, "Id")] = atributo(attrs, "Target");
  }
  const compartidos = [];
  const ss = await zip.texto("xl/sharedStrings.xml");
  if (ss) for (const [, si] of ss.matchAll(/<si>([\s\S]*?)<\/si>/g)) compartidos.push(textosT(si));

  const hojas = {};
  for (const [, attrs] of libro.matchAll(/<sheet\b([^>]*)\/>/g)) {
    const nombre = xmlTexto(atributo(attrs, "name"));
    let destino = destinos[atributo(attrs, "r:id")];
    destino = destino.startsWith("/") ? destino.slice(1) : "xl/" + destino;
    const xml = await zip.texto(destino);
    const celdas = new Map();
    let maxCol = 0;
    for (const [, letras, fila, a, interior = ""] of
      xml.matchAll(/<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const tipo = atributo(a, "t") || "n";
      const v = (interior.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
      let valor;
      if (tipo === "inlineStr") valor = textosT(interior);
      else if (v === undefined) continue;
      else if (tipo === "s") valor = compartidos[+v];
      else if (tipo === "str" || tipo === "e") valor = xmlTexto(v);
      else if (tipo === "b") valor = v === "1";
      else valor = Number(v);
      const c = columna(letras);
      maxCol = Math.max(maxCol, c);
      celdas.set(`${fila},${c}`, valor);
    }
    hojas[nombre] = {
      maxCol,
      valor: (fila, col) => (fila ? celdas.get(`${fila},${typeof col === "string" ? columna(col) : col}`) ?? null : null),
    };
  }
  return { hojas };
}

// --------------------------------------------------------- tabla privada
// Excel o CSV con columnas CEDULA, EMAIL (o CORREO) y, opcionalmente,
// PARTE 1, PARTE 2, PARTE 3 y PUNTOS DEL TALLER (o TALLER).
const claveEncabezado = (s) => String(s ?? "").normalize("NFD").replace(/[̀-ͯ]/g, "")
  .toUpperCase().replace(/[^A-Z0-9]/g, "");
const ALIAS = {
  CEDULA: "cedula", EMAIL: "correo", CORREO: "correo", CORREOUTP: "correo", NOMBREDELESTUDIANTE: "nombre",
  NOMBRE: "nombre", PARTE1: "parte1", PARTE2: "parte2", PARTE3: "parte3", TALLER: "taller",
  PUNTOSDELTALLER: "taller", TOTAL: "total",
};

function filasACampos(filas) {
  const i = filas.findIndex((f) => f.some((c) => claveEncabezado(c) === "CEDULA"));
  if (i < 0) throw new Error('No encuentro la columna "CEDULA" en el archivo de estudiantes.');
  const campos = filas[i].map((c) => ALIAS[claveEncabezado(c)]);
  if (!campos.includes("correo")) throw new Error('No encuentro la columna "EMAIL" en el archivo de estudiantes.');
  const resultado = {};
  for (const fila of filas.slice(i + 1)) {
    const reg = {};
    campos.forEach((campo, k) => { if (campo) reg[campo] = fila[k]; });
    if (texto(reg.cedula)) resultado[normalizarCedula(reg.cedula)] = reg;
  }
  return resultado;
}

function parsearCsv(txt) {
  const sep = (txt.split(/\r?\n/)[0].match(/[\t;,]/) || [","])[0];
  const filas = [];
  let fila = [], campo = "", comillas = false;
  for (let i = 0; i < txt.length; i++) {
    const ch = txt[i];
    if (comillas) {
      if (ch === '"' && txt[i + 1] === '"') { campo += '"'; i++; }
      else if (ch === '"') comillas = false;
      else campo += ch;
    } else if (ch === '"') comillas = true;
    else if (ch === sep) { fila.push(campo); campo = ""; }
    else if (ch === "\n" || ch === "\r") {
      if (ch === "\r" && txt[i + 1] === "\n") i++;
      fila.push(campo); filas.push(fila); fila = []; campo = "";
    } else campo += ch;
  }
  if (campo || fila.length) { fila.push(campo); filas.push(fila); }
  return filas;
}

export async function leerTablaEstudiantes(buffer, nombreArchivo = "") {
  const b = new Uint8Array(buffer);
  if (b[0] === 0x50 && b[1] === 0x4b) {
    const { hojas } = await leerExcel(buffer);
    const hoja = Object.values(hojas)[0];
    const filas = [];
    for (let f = 1; f <= 2000; f++) {
      const fila = [];
      for (let c = 1; c <= hoja.maxCol; c++) fila.push(hoja.valor(f, c));
      filas.push(fila);
    }
    return filasACampos(filas);
  }
  if (/\.xls$/i.test(nombreArchivo)) throw new Error("Guarda el archivo como .xlsx o .csv.");
  return filasACampos(parsearCsv(new TextDecoder().decode(b).replace(/^﻿/, "")));
}

// -------------------------------------------------------------- utilidades
const esNumero = (v) => typeof v === "number" && Number.isFinite(v);
const numero = (v) => (esNumero(v) ? v : null);
const redondear = (v, d = 2) => (esNumero(v) ? Math.round(v * 10 ** d) / 10 ** d : null);
function texto(v) { return v === null || v === undefined ? "" : String(v).trim(); }
const aNumero = (v) => {
  if (esNumero(v)) return v;
  const s = texto(v).replace(",", ".");
  return s === "" || Number.isNaN(Number(s)) ? null : Number(s);
};
function fechaExcel(serial) {
  const d = new Date(Date.UTC(1899, 11, 30) + Math.round(serial) * 86400000);
  return d.toISOString().slice(0, 10);
}

// --------------------------------------------------------------- fichas
/**
 * Arma las fichas a partir del Excel de notas y la tabla de estudiantes.
 * Devuelve { curso, fichas: [{cedula, correo, ficha}], resumen, avisos }.
 */
export function construirFichas(libro, estudiantes, opciones = {}) {
  const maximos = maximosSemestral(opciones.semestral);
  const partesMax = [["Parte 1", maximos.parte1], ["Parte 2", maximos.parte2], ["Parte 3", maximos.parte3]];
  const tallerMax = maximos.taller;
  const h = libro.hojas;
  for (const nombre of ["Configuracion", "Estudiantes", "Actividades", "Notas", "Asistencia", "Calculos"]) {
    if (!h[nombre]) throw new Error(`Al Excel le falta la hoja "${nombre}". ¿Es el archivo de calificaciones?`);
  }
  const { Configuracion: conf, Estudiantes: est, Actividades: actH, Notas: notas, Asistencia: asis, Calculos: calc } = h;
  if (calc.valor(FILA_INICIO, "BH") === null) {
    throw new Error("El Excel no tiene los cálculos guardados. Ábrelo en Excel, guárdalo y vuelve a intentar.");
  }

  const curso = {
    asignatura: texto(conf.valor(4, "B")),
    grupo: texto(conf.valor(5, "B")),
    semestre: texto(conf.valor(6, "B")),
    profesor: texto(conf.valor(7, "B")),
  };
  const categoriasConf = [];
  for (let f = 5; f <= 16; f++) {
    categoriasConf.push([texto(conf.valor(f, 4)), texto(conf.valor(f, 5)), numero(conf.valor(f, 6)) || 0]);
  }
  const nombresCat = Object.fromEntries(categoriasConf.map(([id, nombre]) => [id, nombre]));

  const actividades = [];
  for (let f = 9; f <= 48; f++) {
    const nombre = texto(actH.valor(f, 2));
    if (!nombre) continue;
    const cid = texto(actH.valor(f, 3));
    const fecha = actH.valor(f, 4);
    actividades.push({
      id: texto(actH.valor(f, 1)), nombre, cid,
      categoria: nombresCat[cid] ?? cid,
      fecha: esNumero(fecha) ? fechaExcel(fecha) : texto(fecha),
      maximo: numero(actH.valor(f, 5)),
    });
  }

  const indexar = (hoja) => {
    const m = {};
    for (let f = FILA_INICIO; f <= FILA_FIN; f++) {
      const id = texto(hoja.valor(f, 1));
      if (id) m[id] = f;
    }
    return m;
  };
  const filas = { est: indexar(est), calc: indexar(calc), notas: indexar(notas), asis: indexar(asis) };
  const colPorAct = {};
  for (let k = 3; k <= notas.maxCol; k++) colPorAct[texto(notas.valor(8, k))] = k;
  const sesiones = [];
  for (let k = columna("C"); k <= columna("AP"); k++) {
    const fecha = asis.valor(4, k);
    if (esNumero(fecha)) sesiones.push([k, fechaExcel(fecha)]);
  }

  const fichas = [], resumen = [], avisos = [];
  const sumaPartes = maximos.parte1 + maximos.parte2 + maximos.parte3;
  if (Math.abs(sumaPartes - 100) > 0.001) {
    avisos.push(`Las partes del semestral suman ${sumaPartes} puntos máximos, no 100. Revisa los puntos del semestral.`);
  }
  const cedulasExcel = new Set();
  for (const [idEst, fe] of Object.entries(filas.est)) {
    const nombre = texto(est.valor(fe, 3));
    if (!nombre) continue;
    const cedula = texto(est.valor(fe, 2));
    const ced = normalizarCedula(cedula);
    cedulasExcel.add(ced);
    const privado = estudiantes[ced];
    if (!privado || !texto(privado.correo)) { avisos.push(`Sin correo: ${nombre} (no podrá consultar)`); continue; }

    const fc = filas.calc[idEst], fn = filas.notas[idEst], fa = filas.asis[idEst];

    const especialTxt = texto(est.valor(fe, "G"));
    let letraEspecial = null;
    if (especialTxt) {
      const i = especialTxt.indexOf("-");
      const letra = (i < 0 ? especialTxt : especialTxt.slice(0, i)).trim();
      const desc = i < 0 ? "" : especialTxt.slice(i + 1).trim();
      letraEspecial = { letra, descripcion: desc || especialTxt };
    }

    const categorias = [];
    categoriasConf.forEach(([cid, nomCat, peso], i) => {
      if (!nomCat || !peso) return;
      let puntos, promedio;
      if (cid === "ASIST.") {
        puntos = numero(calc.valor(fc, "BG"));
        const pct = numero(asis.valor(fa, "AX"));
        promedio = pct === null ? null : pct * 100;
      } else {
        puntos = numero(calc.valor(fc, columna("AU") + i));
        promedio = numero(calc.valor(fc, columna("DF") + i));
      }
      categorias.push({
        nombre: nomCat, peso, puntos: redondear(puntos || 0),
        posibles: redondear(peso * 100), promedio: redondear(promedio),
      });
    });

    let notaSemestralExcel = null;
    const detalle = actividades.map((act) => {
      const valor = fn && colPorAct[act.id] ? notas.valor(fn, colPorAct[act.id]) : null;
      const max = act.maximo;
      let puntos, nota, estado;
      if (valor === null || texto(valor) === "") [puntos, nota, estado] = [null, null, "Pendiente"];
      else if (texto(valor).toUpperCase() === "NE") [puntos, nota, estado] = ["NE", 0, "No entregado"];
      else if (esNumero(valor) && max && valor >= 0 && valor <= max) {
        [puntos, nota, estado] = [redondear(valor), redondear(valor / max * 100), "Calificado"];
      } else [puntos, nota, estado] = [texto(valor), null, "En revisión"];
      if (act.cid === "SEMEST.") notaSemestralExcel = nota;
      return { nombre: act.nombre, categoria: act.categoria, fecha: act.fecha, maximo: max, puntos, nota, estado };
    });

    let semestral = null;
    const tieneDesglose = ["parte1", "parte2", "parte3", "taller"].some((k) => texto(privado[k]) !== "");
    if (tieneDesglose) {
      const partes = partesMax.map(([n, m], i) => ({ nombre: n, maximo: m, puntos: aNumero(privado[`parte${i + 1}`]) }));
      const taller = aNumero(privado.taller);
      partes.forEach((p) => {
        if (p.puntos !== null && p.puntos > p.maximo) avisos.push(`${nombre}: ${p.nombre} tiene ${p.puntos} de ${p.maximo} posibles`);
      });
      if (taller !== null && taller > tallerMax) avisos.push(`${nombre}: taller tiene ${taller} de ${tallerMax} posibles`);
      const suma = partes.reduce((s, p) => s + (p.puntos || 0), 0) + (taller || 0);
      semestral = { partes, taller: { puntos: taller, maximo: tallerMax }, total: redondear(Math.min(100, suma)) };
      if (notaSemestralExcel !== null && Math.abs(semestral.total - notaSemestralExcel) > 0.01) {
        avisos.push(`${nombre}: el desglose del semestral suma ${semestral.total}, pero el Excel dice ${notaSemestralExcel}`);
      }
    }

    const ficha = {
      nombre,
      notaFinal: redondear(calc.valor(fc, "BL")),
      letraFinal: texto(calc.valor(fc, "BO")),
      notaAcademica: redondear(calc.valor(fc, "BI")),
      letraAcademica: texto(calc.valor(fc, "BM")),
      acumulado: redondear(calc.valor(fc, "BH")),
      estado: texto(calc.valor(fc, "BP")),
      pendientes: numero(calc.valor(fc, "AT")) || 0,
      letraEspecial,
      observacion: texto(est.valor(fe, "E")),
      asistencia: {
        sesiones: numero(asis.valor(fa, "AQ")),
        presentes: numero(asis.valor(fa, "AR")),
        faltas: numero(asis.valor(fa, "AS")),
        tardanzas: numero(asis.valor(fa, "AT")),
        justificadas: numero(asis.valor(fa, "AU")),
        porcentaje: redondear(asis.valor(fa, "AX"), 4),
        ausencias: redondear(asis.valor(fa, "AY"), 4),
        registro: sesiones.map(([k, fecha]) => [fecha, fa ? texto(asis.valor(fa, k)).toUpperCase() : ""]),
      },
      categorias,
      actividades: detalle,
      semestral,
    };
    fichas.push({ cedula, correo: privado.correo, ficha });
    resumen.push({
      nombre, nota: ficha.notaFinal, letra: letraEspecial ? letraEspecial.letra : ficha.letraFinal,
      estado: letraEspecial ? letraEspecial.descripcion : ficha.estado,
      pendientes: detalle.filter((d) => d.estado === "Pendiente").map((d) => d.nombre),
      semestral: semestral ? semestral.total : null,
    });
  }
  for (const ced of Object.keys(estudiantes)) {
    if (!cedulasExcel.has(ced)) avisos.push(`La cédula ${estudiantes[ced].cedula} está en la lista de correos pero no en el Excel`);
  }
  if (!fichas.length) throw new Error("No se generó ninguna ficha: revisa que las cédulas coincidan en ambos archivos.");
  return { curso, fichas, resumen, avisos };
}
