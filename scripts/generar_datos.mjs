#!/usr/bin/env node
// Genera datos.json desde la línea de comandos (misma lógica que actualizar.html).
// Uso: node scripts/generar_datos.mjs [excel_notas.xlsx] [estudiantes.xlsx|.csv]
import { readFile, writeFile } from "node:fs/promises";
import { leerExcel, leerTablaEstudiantes, construirFichas, cifrarFichas } from "../js/generador.js";

const [excel = "privado/Calificaciones_DLA.xlsx", tabla = "privado/estudiantes.xlsx"] = process.argv.slice(2);
const libro = await leerExcel(await readFile(excel));
const estudiantes = await leerTablaEstudiantes(await readFile(tabla), tabla);
const { curso, fichas, avisos } = construirFichas(libro, estudiantes);
const datos = await cifrarFichas(curso, fichas);
await writeFile("datos.json", JSON.stringify(datos, null, 1) + "\n");
console.log(`Listo: ${fichas.length} fichas cifradas en datos.json`);
for (const a of avisos) console.log("  Aviso:", a);
