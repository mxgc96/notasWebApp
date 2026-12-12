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

1. Guarda el Excel desde Excel (para que las fórmulas queden calculadas) y cópialo como
   `privado/Calificaciones_DLA.xlsx`.
2. Revisa los archivos de apoyo en `privado/`:
   - `correos.csv` → `CEDULA,NOMBRE,EMAIL`
   - `semestral.csv` (opcional) → `CEDULA,PARTE1,PARTE2,PARTE3,TALLER`
     (Parte 1 = 30, Parte 2 = 10, Parte 3 = 60, Taller = 20 adicionales; el total no pasa de 100).
3. Genera los datos cifrados:

   ```bash
   pip install openpyxl cryptography
   python3 scripts/generar_datos.py
   ```

4. Sube `datos.json` a la rama `main`. GitHub Pages publica el cambio en uno o dos minutos.

## Archivos

| Archivo | Qué es |
| --- | --- |
| `index.html` | La página de consulta (HTML, CSS y JavaScript en un solo archivo). |
| `datos.json` | Fichas cifradas, generadas por el script. |
| `scripts/generar_datos.py` | Lee el Excel y genera `datos.json`. |
| `privado/` | Excel y listas con datos personales. **No se sube.** |
