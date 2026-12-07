# Dashboard de un banco ficticio

Panel interactivo que funciona sin internet, con pestañas por tema
(personal, talento humano, clientes, cartera, finanzas, riesgos),
fichas flotantes y gráficos clicables.

**Ver demo:**  https://ecocultura.github.io/dashboard-banco-demo/

## Datos
Todos los datos son sintéticos, generados aleatoriamente.
No corresponden a ninguna entidad ni persona real.

## Cómo se genera
1. Los datos viven en `Banco_Andino_Datos_Analisis_IA.xlsx`.
2. `python build_dashboard.py` lee el Excel y crea el HTML.
3. El HTML es autocontenido: no necesita servidor ni conexión.

## Herramientas
HTML, CSS y JavaScript sin librerías externas; Python con openpyxl.
Desarrollado con asistencia de IA (Claude).
