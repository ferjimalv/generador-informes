# Instrucciones para Claude

Lee LEEME.md para contexto completo del proyecto.

## Resumen rapido

Generador de informes de inversion inmobiliaria. Node.js + Express. Formulario web con 10 bloques (A, J, B, C, D, E, F, G, H, I). Calcula KPIs automaticamente, genera preview interactivo y documento .docx profesional.

## Archivos principales

- `server.js` — Express, endpoints, prompt para Claude
- `lib/calculos.js` — Motor de calculo (KPIs, escenarios, fiscalidad, programa de pagos)
- `lib/generador-docx.js` — Generador del documento Word
- `public/index.html` — Formulario completo (SPA, ~3800 lineas)

## Contexto del negocio

- Promotora inmobiliaria en Espana (Andalucia principalmente)
- Compran inmuebles, reforman, explotan turisticamente y venden
- Captan inversores mediante paquetes de inversion (prestamos a la SL)
- Dos precios: real (lo que se paga) y escrituracion (para fiscalidad)
- IS al 25% (o 15% si empresa nueva creacion)
- Los inversores cobran anualmente los beneficios de explotacion (90% inversores, 10% promotora) y recuperan capital + beneficio fijo a la venta

## Cuidado con

- Radio buttons: usar checked, no value, al cargar de localStorage
- .env: PowerShell crea UTF-16LE, hay parser manual en server.js
- Fotos: multipart via multer, en memoria, no se guardan en disco
- toFixed(): proteger con sf() helper para evitar crash si undefined
- Testigos: JSON en campo hidden, parsear al cargar
