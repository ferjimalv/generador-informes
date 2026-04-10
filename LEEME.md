# Generador de Informes de Inversion Inmobiliaria

## Que es esto

Aplicacion web (Node.js + Express) que genera informes profesionales de viabilidad para operaciones inmobiliarias de compra-reforma-explotacion turistica-venta. Pensado para una promotora que capta inversores mediante paquetes de inversion (prestamos a la SL).

El flujo es: formulario web -> calculo automatico de KPIs -> preview interactivo -> prompt para Claude (textos narrativos) -> documento .docx profesional.

## Stack tecnico

- **Backend**: Node.js + Express (server.js, puerto 3000)
- **Frontend**: HTML unico (public/index.html) con Tailwind CSS via CDN
- **Calculos**: lib/calculos.js (motor de KPIs, escenarios, fiscalidad)
- **Generador docx**: lib/generador-docx.js (libreria `docx`)
- **Uploads**: multer (imagenes en memoria, no se guardan en disco)
- **API Claude**: @anthropic-ai/sdk (opcional, el flujo principal es copiar prompt manualmente)
- **Persistencia local**: localStorage en el navegador (no hay base de datos)

## Como arrancar

```bash
cd C:\proyectos\generador-informes
npm install
# Crear .env con ANTHROPIC_API_KEY (opcional, solo si quieres generacion directa)
# IMPORTANTE: si creas .env desde PowerShell, usar:
# [System.IO.File]::WriteAllText("C:\proyectos\generador-informes\.env", "ANTHROPIC_API_KEY=sk-ant-...", [System.Text.Encoding]::UTF8)
# (PowerShell echo crea UTF-16LE que dotenv no lee; server.js tiene parser manual que soporta ambos)
node server.js
# Abrir http://localhost:3000
```

## Estructura de archivos

```
server.js                  - Express, endpoints, constructor del prompt para Claude
lib/calculos.js            - Motor de calculo: KPIs, escenarios, IRPF, IIVTNU, IS, programa de pagos
lib/generador-docx.js      - Generador del .docx con todas las secciones
public/index.html          - Formulario completo (SPA, ~3800 lineas)
.env                       - API key de Anthropic (no commitear)
```

## Flujo de uso

1. Rellenar formulario (bloques A-J, I)
2. Click "Ver informe provisional" -> preview interactivo con KPIs calculados
3. Si los datos son correctos, "Generar informe definitivo"
4. Se genera un prompt -> copiar a claude.ai -> pegar respuesta JSON
5. Click "Descargar Informe .docx" -> documento Word profesional

## Bloques del formulario

| Bloque | Nombre | Contenido |
|--------|--------|-----------|
| A | Activo | Tipo inmueble, ubicacion, superficie, dormitorios, ano construccion |
| J | Documentacion | Fotos (4 uploads), datos nota simple, estado suministros (electricidad, agua, gas, teleco, alcantarillado) con estimaciones de coste |
| B | Compra | Precio real, precio escrituracion (separados para fiscal), ITP, notaria, registro, gestoria, comision agencia (% + IVA selector) |
| C | Reforma | Tipo reforma (6 tipos), calidad acabados (baja/media/alta), EUR/m2 bidireccional con coste, mobiliario, honorarios, licencias, imprevistos |
| D | Explotacion | Modo (alquiler+venta o solo venta), precio/noche con estacionalidad, ocupacion, comision plataforma, comision gestora (%), gastos operativos, suministros, limpieza, mantenimiento |
| E | Venta | Precio real, precio escrituracion, plusvalia municipal (IIVTNU), comision venta, revalorizacion |
| F | Financiacion | Vehiculo (SL, persona fisica...), modalidad (hipoteca / fondos propios / inversores % fijo / inversores % variable), paquetes de inversion bidireccionales, hipoteca con cuota live |
| G | Inversor | Nombre, experiencia, perfil riesgo, objetivo, horizonte temporal (muy corto a muy largo) |
| H | Mercado | **Identificacion de oportunidad** (perfiles demanda checkboxes, nacionalidades, caracter barrio, oferta similar, calidad oferta, saturacion VUT, obra nueva, cercanias checkboxes, evolucion precios, proyectos zona, **textarea libre justificacion**) + Precio m2 zona (auto desde testigos), tendencia, demanda, competencia, regulacion, testigos de mercado |
| I | Beneficios | Fee gestion promotor (% o fijo), precio venta acordado inversores, destino exceso (promotores o inversores), reparto explotacion a inversores (si/no), comision promotora sobre cashflow, empresa nueva (IS 15%), valor catastral suelo, programa de pagos live, escenarios temporales |

## Precios reales vs escrituracion

Concepto clave del proyecto. Los precios de compra y venta tienen dos valores:
- **Precio real**: lo que se paga/cobra de verdad (para calculos de inversion y rentabilidad)
- **Precio escrituracion**: lo que consta en escritura publica (para calculos fiscales: ITP, IS, IRPF)

El ITP se calcula sobre escrituracion de compra. El IS/IRPF se calcula sobre la ganancia fiscal (escritura venta - inversion escriturada). La inversion total usa el precio real.

## Motor de calculos (lib/calculos.js)

### Funciones exportadas
- `calcularKPIs(datos)` - Calcula todos los KPIs para un conjunto de datos
- `calcularEscenarios(datos)` - Pesimista/Realista/Optimista
- `calcularEscenariosTemporales(datos)` - Comparativa de 3 horizontes temporales segun perfil
- `calcularIRPFGanancia(ganancia)` - Tramos progresivos 2024 (19%-28%)
- `estimarIIVTNU(anos, valorCatastralSuelo)` - Plusvalia municipal RDL 26/2021

### Escenarios
- **Pesimista**: venta -15%, ocupacion -20pp, reforma +15%
- **Realista**: datos del formulario
- **Optimista**: venta +10%, ocupacion +15pp, sin imprevistos reforma

### Escenarios temporales (segun horizonte)
- Muy corto: venta al acabar obra / +6 meses / +1 ano
- Corto: al acabar / +1 ano / +2 anos
- Medio: +2 / +3 / +5 anos
- Largo: +3 / +5 / +7 anos
- Muy largo: +5 / +10 / +15 anos

### Fiscalidad
- IS: 25% general, 15% empresa nueva creacion (2 primeros ejercicios con BI positiva)
- IRPF: tramos progresivos sobre ganancias patrimoniales del ahorro
- IIVTNU: coeficientes RDL 26/2021, tipo municipal estimado 25%
- Amortizacion: 3% sobre 50% valor compra (valor construccion aprox)

### Modalidades de financiacion
- **Hipoteca**: cuota francesa, deuda pendiente al vender, cancelacion anticipada
- **Fondos propios**: sin financiacion externa
- **Inversores % fijo**: rentabilidad fija anual sobre capital aportado
- **Inversores % variable**: rentabilidad proporcional al beneficio real

### Programa de pagos
Genera array de { ano, concepto, importe, acumulado } con:
- Ano 0: desembolso capital propio
- Anos 1-N: cashflow neto (si alquiler) o gastos tenencia (si solo venta)
- Si hay inversores con reparto: desglose promotora vs inversores
- Ano venta: cobro neto (precio - deuda - gastos - impuestos - fee)

### Distribucion inversores
Calcula por paquete: capital, cashflow anual de explotacion (si reparte), retorno final, rentabilidad total. Tiene en cuenta: fee gestion promotor, exceso sobre precio acordado, comision promotora sobre cashflow.

## Generador docx (lib/generador-docx.js)

### Secciones del documento
1. **Portada** - Nombre proyecto, ubicacion, inversion total, ROI, beneficio neto, fecha, inversor
2. **Documentacion grafica y registral** - Fotos (ImageRun), datos nota simple, estado suministros con tabla de costes
3. **Seccion I: Resumen Ejecutivo** - Texto Claude + tarjetas KPI
4. **Seccion II: Escenarios** - Tabla comparativa 3 columnas + desglose inversion + gastos operativos
5. **Seccion III: Analisis Activo y Mercado** - Texto Claude
6. **Seccion IV: Riesgos** - Tabla Claude + alerta ROI
7. **Seccion V: Conclusion** - Texto Claude + resultado final con escrituracion y fee
8. **Seccion VI: Programa de Beneficios** - Tabla escrituracion, programa de pagos, distribucion inversores, resumen fiscal, escenarios temporales
9. **Seccion VII: Proceso de Inversion** (solo si inversores) - Resumen oportunidad, ficha paquete, calendario, como cobra el inversor, ejemplo numerico, garantias, disclaimer
10. **Contrato de Prestamo Participativo** (solo si inversores) - Modelo orientativo con clausulas: partes, objeto, importe, plazo, retribucion, distribucion explotacion, devolucion, garantias, no cancelacion, informacion, jurisdiccion
11. **Disclaimer** general

### Estilo visual
- Color principal: #1B3A5C (azul oscuro), secundario: #2E6DA4
- Tablas con cabeceras azules y filas alternadas gris
- Cajas de alerta con borde lateral (verde=ok, naranja=atencion, rojo=critico)
- Tarjetas KPI con valor grande centrado sobre fondo azul
- Fuente: Calibri

## Endpoints API

| Endpoint | Metodo | Descripcion |
|----------|--------|-------------|
| `/` | GET | Formulario HTML |
| `/api/generar-prompt` | POST (JSON) | Calcula KPIs + genera prompt para Claude. Devuelve { prompt, escenarios, escenariosTemporales, datos } |
| `/api/generar-docx` | POST (multipart) | Recibe textosIA + escenarios + datos + fotos. Genera y descarga .docx |
| `/api/generar-informe` | POST (JSON) | Modo directo: llama a Claude API + genera .docx (requiere ANTHROPIC_API_KEY) |

## Estimaciones inteligentes

El formulario estima automaticamente valores en cascada:
- **Activo**: superficie construida desde util (+15%), banos desde dormitorios
- **Compra**: ITP, notaria, registro, gestoria (sobre precio escrituracion). Comision agencia con % e IVA
- **Reforma**: EUR/m2 por tipo+calidad (bidireccional con coste total), mobiliario, honorarios, licencias, duracion
- **Explotacion**: precio/noche por dormitorios+calidad, temporada alta/baja desde media, comunidad/IBI/seguro/suministros/mantenimiento/limpieza
- **Venta**: precio sugerido (inversion+30%), plusvalia IIVTNU, notaria venta
- **Financiacion**: capital 30%, hipoteca 70% LTV, cuota mensual, intereses, gastos apertura
- **Mercado**: precio m2 zona auto desde testigos
- **Suministros**: coste gestion segun estado (activo=30EUR, sin CUPS=400EUR, sin acometida=900EUR, etc.)

## Barra flotante

Panel fijo en la parte inferior con: Inversion total, Cashflow/mes, Precio venta, ROI, Beneficio bruto. Se actualiza en tiempo real.

## Preview interactivo

Antes de generar el docx, se muestra un informe provisional completo con:
- Portada con KPIs
- Documentacion y datos registrales (con fotos)
- Campos editables (precio compra, reforma, noche, venta) que recalculan todo
- Tablas de escenarios, gastos, programa de pagos
- Seccion de proceso de inversion para inversores
- Alerta de ROI coloreada

## Cosas importantes a saber

- **localStorage**: los datos del formulario se guardan automaticamente. El boton "Reiniciar" los borra. Los radio buttons (d_modo, c_calidad) necesitan tratamiento especial en load/save (marcar checked, no cambiar value).
- **Radio buttons**: getFormData() solo recoge el checked. loadFromLocalStorage() busca el radio con el value guardado y lo marca.
- **.env encoding**: PowerShell crea archivos UTF-16LE. server.js tiene parser manual que detecta BOM FF FE y convierte.
- **Fotos**: se envian como multipart via FormData al endpoint generar-docx. Se mantienen en memoria (multer memoryStorage), no se guardan en disco.
- **Testigos**: se guardan en un campo hidden h_testigos como JSON string. Se persisten en localStorage.
- **El contrato es un modelo orientativo** que debe ser revisado por asesor legal. No es un documento juridico final.

## Dependencias

- express: servidor web
- cors: cross-origin
- docx: generacion de .docx
- multer: upload de imagenes
- dotenv: variables de entorno (instalado pero no se usa, hay parser manual)
- @anthropic-ai/sdk: API de Claude (opcional)
