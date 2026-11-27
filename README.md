# Convertidor Bancolombia & Recaudos a Excel (1 sola hoja)

Aplicación web 100% estática (HTML + CSS + JavaScript) para convertir extractos **PDF de Bancolombia** y depurar archivos Excel de **GanaGana**, **SuChance** y **Paga Todo** en un archivo `.xlsx` limpio de **una sola hoja**, con filtros, encabezado inmovilizado y fila de `TOTAL`.

## Módulos incluidos
1. **Bancolombia (PDF):** Lee todas las páginas del extracto/movimientos y los consolida en 1 hoja con créditos, débitos y neto.
2. **GanaGana (`.xlsx`, `.xls`, `.csv`):** Deja únicamente: `FECHA`, `Nombre Oficina`, `Colilla`, `Nombre Cliente`, `Número Factura`, `Valor Recaudado`, `Referencia de Pago`.
3. **SuChance (`.xlsx`, `.xls`, `.csv`):** Deja únicamente: `Fecha Pago`, `id oficina`, `nom oficina`, `Nombre Cliente`, `Valor Recaudo`, `cc`.
4. **Paga Todo (`.xlsx`, `.xls`, `.csv`):** Deja únicamente: `Fecha`, `Tipo de Usuario`, `Usuario`, `Terminal (Volumen)`, `cedula`, `NOMBRE`, `TELEFONO`, `Id Transaccion`, `Valor`, `Numero Transaccion`.

## Privacidad y compatibilidad
- **100% local en el navegador** (`PDF.js` + `SheetJS` + `ExcelJS`): ningún archivo financiero se envía a servidores externos.
- Funciona en **Windows, Linux y macOS** desde cualquier navegador moderno.
- Publicado en: https://coordplaneacioncarteranal-del.github.io/bancolombia-pdf-excel/
