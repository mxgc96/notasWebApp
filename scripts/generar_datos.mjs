#!/usr/bin/env node
// Genera datos.json desde la línea de comandos (misma lógica que actualizar.html).
// Uso: node scripts/generar_datos.mjs [excel_notas.xlsx] [estudiantes.xlsx|.csv]
//        [--parte1=30] [--parte2=10] [--parte3=60] [--taller=3]   (puntos máximos del semestral)
import { readFile, writeFile } from "node:fs/promises";
import { leerExcel, leerTablaEstudiantes, construirFichas, cifrarFichas } from "../js/generador.js";

const args = process.argv.slice(2);
const semestral = Object.fromEntries(args.filter((a) => a.startsWith("--")).map((a) => a.slice(2).split("=")));
const [excel = "privado/Calificaciones_DLA.xlsx", tabla = "privado/estudiantes.xlsx"] = args.filter((a) => !a.startsWith("--"));
const libro = await leerExcel(await readFile(excel));
const estudiantes = await leerTablaEstudiantes(await readFile(tabla), tabla);
const { curso, fichas, avisos } = construirFichas(libro, estudiantes, { semestral });
const datos = await cifrarFichas(curso, fichas);
await writeFile("datos.json", JSON.stringify(datos, null, 1) + "\n");
console.log(`Listo: ${fichas.length} fichas cifradas en datos.json`);
for (const a of avisos) console.log("  Aviso:", a);
