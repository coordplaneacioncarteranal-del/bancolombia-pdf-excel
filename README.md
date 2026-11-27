# Convertidor PDF Bancolombia a Excel (1 sola hoja)

Aplicación web 100% estática (HTML + CSS + JavaScript) para convertir archivos PDF de movimientos de **Bancolombia** de múltiples páginas en un archivo **Excel (`.xlsx`) en una sola hoja**, con formato contable, filtros, encabezado inmovilizado y fila de `TOTAL`.

## Características
- **100% privado:** Todo el procesamiento se ejecuta en el navegador del usuario (`PDF.js` + `ExcelJS`). Ningún PDF ni dato bancario se envía a servidores externos.
- **Múltiples páginas a 1 sola hoja:** Lee todas las páginas del PDF, une referencias de varias líneas (incluso entre saltos de página) y conserva los ceros a la izquierda.
- **Soporte multiarchivo:** Puedes subir varios PDFs a la vez y descargar cada uno individualmente o todos consolidados en un solo Excel de 1 hoja.
- **Vista previa y filtro en vivo:** Revisa totales (créditos, débitos, neto) y busca movimientos antes de descargar.
- **Listo para GitHub Pages:** Sin backend, sin compilación y sin costos de hosting.

## Cómo publicarlo en GitHub Pages

1. Crea un repositorio nuevo en GitHub (por ejemplo, `bancolombia-pdf-excel`).
2. Desde esta carpeta, conecta tu repositorio y sube los archivos:
   ```bash
   git remote add origin https://github.com/TU_USUARIO/bancolombia-pdf-excel.git
   git branch -M main
   git push -u origin main
   ```
3. En GitHub, ve a **Settings → Pages**:
   - En **Source**, selecciona **Deploy from a branch**.
   - Selecciona la rama **`main`** y la carpeta **`/ (root)`**, luego haz clic en **Save**.
4. En 1–2 minutos tu web quedará activa en:
   `https://TU_USUARIO.github.io/bancolombia-pdf-excel/`

## Uso local (opcional)
Puedes abrir `index.html` directamente en Chrome/Edge o servirlo localmente con:
```bash
python -m http.server 8080
```
y abrir `http://localhost:8080`.
