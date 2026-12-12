# notasWebApp

Aplicación web para la gestión de notas.

Página donde los estudiantes de **Desarrollo Lógico y Algoritmos (grupo 4EG713)** consultan su
calificación con su **cédula** y su **correo UTP**. Muestra lo mismo que la hoja *Ficha* del Excel
del profesor: nota final, letra, rendimiento por categoría, detalle de actividades, asistencia y
el desglose del examen semestral.

## Cómo protege los datos

- El Excel, las cédulas y los correos **nunca se suben** al repositorio: viven en la carpeta
  `privado/`, que está en `.gitignore`.
- Lo único que se publica es `datos.json`: una ficha **cifrada** (AES-256-GCM) por estudiante.
  Cada ficha solo se abre con la cédula y el correo de ese estudiante; la clave se deriva en el
  navegador con PBKDF2 (250 000 iteraciones), así que ni la página ni GitHub conocen las notas
  en claro.
- La página no usa servidor ni base de datos: es HTML estático en GitHub Pages.

## Actualizar las notas

1. Actualiza las notas en tu Excel y **guárdalo desde Excel** (así quedan calculadas las fórmulas).
2. Abre **https://mxgc96.github.io/notasWebApp/actualizar.html** y elige dos archivos:
   - el Excel de calificaciones;
   - la lista de estudiantes (`.xlsx` o `.csv`) con las columnas `CEDULA`, `EMAIL`, `PARTE 1`,
     `PARTE 2`, `PARTE 3` y `PUNTOS DEL TALLER`.
   - En **Puntos máximos del semestral** ajusta cuánto vale cada parte y el taller (por defecto
     Parte 1 = 30, Parte 2 = 10, Parte 3 = 60 y taller = 3 adicionales; el total no pasa de 100).
     La página recuerda los últimos valores que usaste.
3. Revisa el resumen y los avisos, y pulsa **Descargar datos.json**.
4. Súbelo en https://github.com/mxgc96/notasWebApp/upload/main (arrastrar y *Commit changes*).
   Los estudiantes ven las notas nuevas en uno o dos minutos.

Los archivos se procesan dentro del navegador: no se envían a ningún servidor.

También se puede generar desde la terminal (Node 18 o superior, sin instalar nada más):

```bash
node scripts/generar_datos.mjs privado/Calificaciones_DLA.xlsx privado/estudiantes.xlsx --taller=3
```

Opcionales: `--parte1=`, `--parte2=`, `--parte3=` y `--taller=` para los puntos máximos del semestral.

## Archivos

| Archivo | Qué es |
| --- | --- |
| `index.html` | Página de consulta para los estudiantes. |
| `actualizar.html` | Página del profesor para generar `datos.json` desde el Excel. |
| `datos.json` | Fichas cifradas que lee la página de consulta. |
| `js/generador.js` | Lógica compartida: lee el Excel, arma las fichas y las cifra. Si lo cambias, sube el número `?v=` con que lo importan `index.html` y `actualizar.html`, para que los navegadores no usen una copia vieja. |
| `scripts/generar_datos.mjs` | Lo mismo que `actualizar.html`, desde la terminal. |
| `privado/` | Excel y listas con datos personales. **No se sube.** |
