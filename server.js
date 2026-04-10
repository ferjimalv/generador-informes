const fs = require('fs');
const express = require('express');
const cors = require('cors');
const path = require('path');

// Cargar .env manualmente (soporta UTF-8 y UTF-16LE de PowerShell)
try {
  const envPath = path.join(__dirname, '.env');
  let envContent = fs.readFileSync(envPath);
  if (envContent[0] === 0xFF && envContent[1] === 0xFE) {
    envContent = envContent.toString('utf16le').replace(/^\uFEFF/, '');
  } else {
    envContent = envContent.toString('utf8').replace(/^\uFEFF/, '');
  }
  envContent.split('\n').forEach(line => {
    const match = line.trim().match(/^([^#=]+)=(.*)$/);
    if (match && !process.env[match[1].trim()]) {
      process.env[match[1].trim()] = match[2].trim();
    }
  });
} catch {}

const multer = require('multer');
const { calcularKPIs, calcularEscenarios, calcularEscenariosTemporales } = require('./lib/calculos');
const { generarDocx } = require('./lib/generador-docx');

const app = express();
const PORT = 3000;

const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 10 * 1024 * 1024 } });
const fotoFields = upload.fields([
  { name: 'foto_estado_actual', maxCount: 1 },
  { name: 'foto_terminaciones', maxCount: 1 },
  { name: 'foto_plano', maxCount: 1 },
  { name: 'foto_entorno', maxCount: 1 },
]);

app.use(cors());
app.use(express.json({ limit: '10mb' }));
app.use(express.static(path.join(__dirname, 'public')));

app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

// ================================
// Construir el prompt para Claude
// ================================
function construirPrompt(datos, escenarios) {
  const k = escenarios.realista;
  const p = escenarios.pesimista;
  const o = escenarios.optimista;
  const sf = (v) => (v || 0).toFixed(2);

  // Modalidad de financiación
  const modalLabels = { hipoteca: 'Con hipoteca', fondos_propios: 'Fondos propios', inversores_fijo: 'Inversores (% fijo)', inversores_variable: 'Inversores (% variable)' };
  const modalidad = datos.f_modalidad || 'hipoteca';
  const esInversores = modalidad.startsWith('inversores');

  // Testigos
  let testigosTexto = '';
  try {
    const testigos = typeof datos.h_testigos === 'string' ? JSON.parse(datos.h_testigos) : (datos.h_testigos || []);
    if (testigos.length > 0) {
      const meses = ['','Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic'];
      testigosTexto = '\n\nTESTIGOS DE MERCADO (comparables):\n' + testigos.map((t, i) => {
        let linea = `${i+1}. ${t.dir || 'Sin dir'} — ${t.precio ? t.precio + '€' : '?'} — ${t.sup ? t.sup + 'm²' : '?'} — ${t.m2 ? t.m2 + '€/m²' : '?'} — ${t.estado} ${t.notas ? '— ' + t.notas : ''}`;
        if (t.precios && t.precios.length > 0) {
          linea += '\n   Precios/noche: ' + t.precios.map(p => {
            const periodo = (p.mesDesde && p.mesHasta) ? ' (' + meses[p.mesDesde] + '-' + meses[p.mesHasta] + ')' : '';
            return p.precioNoche + '€ ' + p.label + periodo;
          }).join(' | ');
        }
        return linea;
      }).join('\n');
    }
  } catch {}

  // Programa de pagos
  let programaTexto = '';
  if (k.programaPagos && k.programaPagos.length > 0) {
    programaTexto = '\n\nPROGRAMA DE PAGOS (escenario realista):\n' + k.programaPagos.map(pp =>
      `Año ${pp.ano}: ${pp.concepto} → ${pp.importe > 0 ? '+' : ''}${Math.round(pp.importe)}€ (acum: ${Math.round(pp.acumulado)}€)`
    ).join('\n');
  }

  // Distribución inversores
  let distTexto = '';
  if (k.distribucionInversores) {
    const d = k.distribucionInversores;
    distTexto = `\n\nDISTRIBUCIÓN A INVERSORES:
- ${d.numPaquetes} paquetes de ${d.importePaquete}€ = ${d.capitalTotal}€ capital captado
- Retorno por paquete: ${d.retornoPorPaquete}€ (${sf(d.rentTotalPct)}% rentabilidad total)
- Fee gestión promotor: ${d.feeGestion}€
- Modelo: ${d.tipo === 'fijo' ? 'Rentabilidad fija ' + d.rentFija + '% anual' : 'Rentabilidad variable según venta'}`;
    if (d.reparteExplotacion) {
      distTexto += `\n- Reparto de explotación: Sí — ${d.cashflowPorPaqueteAnual}€/paquete/año (promotora retiene ${d.comisionPromotoraPct}%)`;
    }
  }

  return `Eres un analista de inversiones inmobiliarias en España. Genera un análisis profesional para el siguiente proyecto de inversión.

DATOS DEL ACTIVO:
- Proyecto: ${datos.a_nombre_proyecto || 'Sin nombre'}
- Tipo: ${datos.a_tipo_inmueble || 'No especificado'}
- Ubicación: ${[datos.a_direccion, datos.a_localidad, datos.a_provincia].filter(Boolean).join(', ')}
- Superficie: ${datos.a_superficie_util || '?'}m² útiles, ${datos.a_superficie_construida || '?'}m² construidos
- Dormitorios: ${datos.a_dormitorios || '?'}, Baños: ${datos.a_banos || '?'}
- Año construcción: ${datos.a_ano_construccion || '?'}
- Descripción: ${datos.a_descripcion || 'No proporcionada'}

OPERACIÓN DE COMPRA:
- Precio real de compra: ${k.precioCompra}€
- Precio de escrituración: ${k.precioEscrituraCompra}€
- Gastos adquisición (ITP sobre escritura): ${k.gastosCompra}€
- Coste total compra: ${k.costeTotalCompra}€

REFORMA:
- Tipo: ${datos.c_tipo_reforma || 'No especificada'}
- Calidad acabados: ${datos.c_calidad || 'media'}
- Coste total reforma: ${k.costeTotalReforma}€
- Duración obra: ${datos.c_duracion_obra || '?'} meses
- Descripción: ${datos.c_descripcion_reforma || 'No proporcionada'}

MODELO DE EXPLOTACIÓN: ${k.esAlquiler ? 'Alquiler turístico + Venta posterior' : 'Solo venta (sin alquiler)'}
${k.esAlquiler ? `EXPLOTACIÓN TURÍSTICA:
- Ingreso bruto anual: ${Math.round(k.ingresoBrutoAnual)}€
- Gastos operativos anuales: ${Math.round(k.gastosOperativosAnual)}€
- Ingreso neto anual: ${Math.round(k.ingresoNetoAnual)}€
- Cashflow mensual neto: ${Math.round(k.cashflowNetoMensual)}€
- Yield bruto: ${sf(k.yieldBruto)}%, Yield neto: ${sf(k.yieldNeto)}%
- Plataforma: ${datos.d_plataformas || 'No especificada'}
- Comisión gestora: ${datos.d_comision_gestora_pct || 0}%
- Licencia turística: ${datos.d_licencia_turistica || 'No especificada'}` : `GASTOS DE TENENCIA ANUALES: ${Math.round(k.gastosOperativosAnual)}€ (sin ingresos)`}
- Años hasta venta: ${k.anosOperacion}

VENTA:
- Precio real de venta objetivo: ${k.precioVenta}€
- Precio de escrituración venta: ${k.precioEscrituraVenta}€
- Gastos de venta: ${Math.round(k.gastosVenta)}€
- Plusvalía municipal estimada: ${Math.round(k.plusvaliaMunicipal)}€

FINANCIACIÓN:
- Modalidad: ${modalLabels[modalidad] || modalidad}
- Vehículo: ${datos.f_vehiculo || 'No especificado'}
- Capital propio: ${k.capitalPropio}€
${k.importeHipoteca > 0 ? `- Hipoteca: ${k.importeHipoteca}€ al ${datos.f_tipo_interes || '?'}% a ${datos.f_plazo_hipoteca || '?'} años
- Cuota mensual: ${Math.round(k.cuotaMensualHipoteca)}€` : '- Sin hipoteca'}
${esInversores ? `- Paquetes inversores: ${datos.f_num_paquetes || 0} x ${datos.f_importe_paquete || 0}€` : ''}

FISCALIDAD:
- Ganancia fiscal (sobre escrituración): ${Math.round(k.gananciaFiscal)}€
- Ganancia real: ${Math.round(k.gananciaVenta)}€
- Impuesto venta (IS ${datos.i_empresa_nueva === 'si' ? '15% empresa nueva' : '25%'}): ${Math.round(k.impuestoVenta)}€
- Impuestos explotación total: ${Math.round(k.impuestosExplotacionTotal)}€
- Total impuestos: ${Math.round(k.totalImpuestos)}€
${k.feeGestionTotal > 0 ? `- Fee gestión promotor: ${Math.round(k.feeGestionTotal)}€` : ''}

RESULTADO:
- Inversión total: ${k.inversionTotal}€
- Beneficio bruto: ${Math.round(k.beneficioBruto)}€
- Beneficio neto: ${Math.round(k.beneficioNeto)}€
- ROI sobre inversión: ${sf(k.ROIsobreInversion)}%
- Rentabilidad anualizada: ${sf(k.rentabilidadAnualizada)}%
- Multiplicador de capital: ${sf(k.multiplicadorCapital)}x

ESCENARIOS:
- Pesimista: ROI ${sf(p.ROIsobreInversion)}%, Beneficio neto ${Math.round(p.beneficioNeto)}€
- Optimista: ROI ${sf(o.ROIsobreInversion)}%, Beneficio neto ${Math.round(o.beneficioNeto)}€
${programaTexto}${distTexto}

IDENTIFICACIÓN DE LA OPORTUNIDAD:
${(() => {
  const demanda = [];
  if (datos.h_demanda_residencial) demanda.push('residencia habitual');
  if (datos.h_demanda_segunda_nacional) demanda.push('segunda residencia nacional');
  if (datos.h_demanda_segunda_extranjera) demanda.push('segunda residencia extranjera');
  if (datos.h_demanda_turistica_inv) demanda.push('inversores para alquiler turístico');
  if (datos.h_demanda_larga_temporada) demanda.push('alquiler larga temporada');
  if (datos.h_demanda_estudiantes) demanda.push('zona universitaria/estudiantes');
  if (datos.h_demanda_nomadas) demanda.push('nómadas digitales/estancias medias');
  return demanda.length ? '- Perfiles de demanda detectados: ' + demanda.join(', ') : '- Perfiles de demanda: no indicados';
})()}
${datos.h_nacionalidades ? '- Nacionalidades predominantes: ' + datos.h_nacionalidades : ''}
- Carácter del barrio: ${datos.h_caracter_barrio || 'No indicado'}
- Oferta de producto similar: ${datos.h_oferta_similar || 'No indicada'}
- Calidad de la oferta existente: ${datos.h_calidad_oferta || 'No indicada'}
- Saturación de VUT: ${datos.h_saturacion_vut || 'No indicada'}
- Obra nueva compitiendo: ${datos.h_obra_nueva || 'No indicado'}
- Evolución de precios: ${datos.h_evolucion_precios || 'No indicada'}
${datos.h_proyectos_zona ? '- Proyectos/infraestructuras en marcha: ' + datos.h_proyectos_zona : ''}
${(() => {
  const cercanias = [];
  if (datos.h_cerca_playa) cercanias.push('playa');
  if (datos.h_cerca_centro) cercanias.push('centro ciudad');
  if (datos.h_cerca_aeropuerto) cercanias.push('aeropuerto');
  if (datos.h_cerca_ave) cercanias.push('AVE');
  if (datos.h_cerca_autovia) cercanias.push('autovía');
  if (datos.h_cerca_hospital) cercanias.push('hospital');
  if (datos.h_cerca_colegios) cercanias.push('colegios/universidad');
  if (datos.h_cerca_comercio) cercanias.push('zona comercial');
  if (datos.h_cerca_ocio) cercanias.push('ocio/restauración');
  if (datos.h_cerca_transporte) cercanias.push('transporte público');
  return cercanias.length ? '- Cercanías y servicios: ' + cercanias.join(', ') : '';
})()}
${datos.h_justificacion_oportunidad ? '\nJUSTIFICACIÓN DE LA OPORTUNIDAD (observación directa del promotor):\n' + datos.h_justificacion_oportunidad : ''}

CONTEXTO DE MERCADO:
- Precio m² zona: ${datos.h_precio_m2_zona || '?'}€
- Tendencia: ${datos.h_tendencia || 'No especificada'}
- Demanda turística: ${datos.h_demanda_turistica || 'No especificada'}
- Competencia: ${datos.h_competencia || 'No especificada'}
- Regulación: ${datos.h_regulacion || 'No especificada'}
- Notas: ${datos.h_notas_mercado || 'No proporcionadas'}${testigosTexto}

SITUACIÓN REGISTRAL:
- Nº finca: ${datos.j_num_finca || 'No indicado'}
- Titular: ${datos.j_titular || 'No indicado'}
- Superficie registral: ${datos.j_superficie_registral || 'No indicada'} m²
- Cargas: ${datos.j_cargas === 'si' ? 'SÍ — ' + (datos.j_cargas_detalle || 'Ver nota simple') : datos.j_cargas === 'desconocido' ? 'Pendiente de verificar' : 'Libre de cargas'}
${datos.j_notas_registrales ? '- Notas: ' + datos.j_notas_registrales : ''}

ESTADO DE SUMINISTROS:
- Electricidad: ${datos.j_elec_estado || 'Pendiente'}${datos.j_elec_cups ? ' (CUPS: ' + datos.j_elec_cups + ')' : ''}${datos.j_elec_potencia ? ' — ' + datos.j_elec_potencia + 'kW' : ''} — Coste gestión: ${datos.j_elec_coste || '?'}€
- Agua: ${datos.j_agua_estado || 'Pendiente'} — Coste gestión: ${datos.j_agua_coste || '?'}€
- Gas: ${datos.j_gas_estado || 'Pendiente'} — Coste gestión: ${datos.j_gas_coste || '?'}€
- Telecomunicaciones: ${datos.j_telco_estado || 'Pendiente'}${datos.j_telco_tipo ? ' (' + datos.j_telco_tipo + ')' : ''} — Coste gestión: ${datos.j_telco_coste || '?'}€

PERFIL INVERSOR:
- Nombre: ${datos.g_nombre_inversor || 'No especificado'}
- Experiencia: ${datos.g_experiencia || 'No especificada'}
- Perfil riesgo: ${datos.g_perfil_riesgo || 'No especificado'}
- Objetivo: ${datos.g_objetivo || 'No especificado'}
- Horizonte: ${datos.g_horizonte || 'No especificado'}

Genera un análisis profesional en español. Ten en cuenta la estructura de financiación${esInversores ? ' con inversores externos' : ''}, el modelo de explotación${k.esAlquiler ? ' turística' : ' sin alquiler'} y la diferencia entre precios reales y de escrituración para la fiscalidad. MUY IMPORTANTE: utiliza la información de "IDENTIFICACIÓN DE LA OPORTUNIDAD" y la "JUSTIFICACIÓN" del promotor para argumentar en el análisis de mercado por qué esta operación tiene sentido, qué se ha detectado en la zona, y por qué el producto que se va a crear tiene demanda. No uses frases genéricas; basa el análisis en los datos concretos proporcionados. Responde ÚNICAMENTE con un JSON válido (sin markdown, sin backticks) con esta estructura exacta:
{
  "resumenEjecutivo": "3-4 párrafos separados por \\n\\n con el resumen ejecutivo del proyecto, incluyendo los KPIs más relevantes, el modelo de explotación y la oportunidad de mercado detectada",
  "analisisActivo": "2 párrafos sobre las características del activo, su potencial y las particularidades de la reforma",
  "analisisMercado": "2-3 párrafos sobre la oportunidad detectada: perfiles de demanda, estado de la oferta, saturación, calidad de la competencia, evolución de precios, cercanías, y por qué este producto encaja en este mercado${testigosTexto ? '. Mencionar los testigos de mercado comparables como referencia de precios' : ''}",
  "analisisRiesgos": [
    {"riesgo": "nombre del riesgo", "probabilidad": "Alta/Media/Baja", "impacto": "Alto/Medio/Bajo", "mitigacion": "estrategia de mitigación"},
    {"riesgo": "nombre del riesgo", "probabilidad": "Alta/Media/Baja", "impacto": "Alto/Medio/Bajo", "mitigacion": "estrategia de mitigación"},
    {"riesgo": "nombre del riesgo", "probabilidad": "Alta/Media/Baja", "impacto": "Alto/Medio/Bajo", "mitigacion": "estrategia de mitigación"}
  ],
  "conclusion": "2 párrafos con la conclusión general y los próximos pasos recomendados, adaptados al perfil del inversor${esInversores ? ' y la estructura de inversores' : ''}"
}`;
}

// ================================
// PASO 1: Calcular KPIs y generar prompt
// ================================
app.post('/api/generar-prompt', (req, res) => {
  try {
    const datos = req.body;
    console.log('Paso 1: Calculando KPIs...');

    const escenarios = calcularEscenarios(datos);
    const escenariosTemporales = calcularEscenariosTemporales(datos);
    const prompt = construirPrompt(datos, escenarios);

    console.log(`KPIs calculados. ROI realista: ${escenarios.realista.ROIsobreInversion.toFixed(2)}%`);

    res.json({ prompt, escenarios, escenariosTemporales, datos });
  } catch (error) {
    console.error('Error en paso 1:', error.message);
    res.status(500).json({ error: error.message });
  }
});

// ================================
// PASO 2: Recibir respuesta de Claude y generar .docx
// ================================
app.post('/api/generar-docx', fotoFields, async (req, res) => {
  try {
    // Puede venir como multipart (con fotos) o como JSON
    let body = req.body;
    if (typeof body.datos === 'string') {
      body = { textosIA: body.textosIA, escenarios: JSON.parse(body.escenarios), datos: JSON.parse(body.datos) };
    }
    const { textosIA, escenarios, datos } = body;
    console.log('Paso 2: Generando documento Word...');

    // Recopilar fotos como buffers
    const fotos = {};
    const fotoNames = ['foto_estado_actual', 'foto_terminaciones', 'foto_plano', 'foto_entorno'];
    const fotoLabels = { foto_estado_actual: 'Estado actual', foto_terminaciones: 'Referencia terminaciones', foto_plano: 'Plano de distribucion', foto_entorno: 'Entorno y zona' };
    fotoNames.forEach(name => {
      if (req.files && req.files[name] && req.files[name][0]) {
        fotos[name] = { buffer: req.files[name][0].buffer, label: fotoLabels[name] };
      }
    });

    // Parsear textosIA si viene como string
    let textos = textosIA;
    if (typeof textos === 'string') {
      const jsonMatch = textos.match(/\{[\s\S]*\}/);
      if (jsonMatch) {
        textos = JSON.parse(jsonMatch[0]);
      } else {
        textos = JSON.parse(textos);
      }
    }

    const escenariosTemporales = calcularEscenariosTemporales(datos);
    const buffer = await generarDocx(datos, escenarios, textos, escenariosTemporales, fotos);
    console.log('Documento generado correctamente.');

    const nombreArchivo = `Informe_${(datos.a_nombre_proyecto || 'Inversion').replace(/[^a-zA-Z0-9]/g, '_')}.docx`;
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition', `attachment; filename="${nombreArchivo}"`);
    res.send(buffer);

  } catch (error) {
    console.error('Error en paso 2:', error.message);
    res.status(500).json({ error: 'Error al generar el documento. Verifica que el JSON de Claude sea válido: ' + error.message });
  }
});

// ================================
// Endpoint original (con API key) — se mantiene por si recarga créditos
// ================================
app.post('/api/generar-informe', async (req, res) => {
  try {
    const datos = req.body;
    const Anthropic = require('@anthropic-ai/sdk');
    const client = new Anthropic();

    console.log('Modo directo: Calculando KPIs...');
    const escenarios = calcularEscenarios(datos);
    const prompt = construirPrompt(datos, escenarios);

    console.log('Llamando a Claude API...');
    const message = await client.messages.create({
      model: 'claude-sonnet-4-6-20250514',
      max_tokens: 4000,
      messages: [{ role: 'user', content: prompt }],
    });

    let textosIA;
    const textoRespuesta = message.content[0].text.trim();
    try {
      textosIA = JSON.parse(textoRespuesta);
    } catch {
      const jsonMatch = textoRespuesta.match(/\{[\s\S]*\}/);
      textosIA = jsonMatch ? JSON.parse(jsonMatch[0]) : {
        resumenEjecutivo: textoRespuesta,
        analisisActivo: 'Análisis del activo no disponible.',
        analisisMercado: 'Análisis de mercado no disponible.',
        analisisRiesgos: [
          { riesgo: 'Riesgo de mercado', probabilidad: 'Media', impacto: 'Alto', mitigacion: 'Diversificación y análisis continuo' },
          { riesgo: 'Riesgo regulatorio', probabilidad: 'Media', impacto: 'Alto', mitigacion: 'Asesoramiento legal especializado' },
          { riesgo: 'Sobrecostes de reforma', probabilidad: 'Alta', impacto: 'Medio', mitigacion: 'Margen de contingencia del 10-15%' },
        ],
        conclusion: 'Consulte con un profesional para validar estas proyecciones.',
      };
    }

    const escenariosTemp = calcularEscenariosTemporales(datos);
    const buffer = await generarDocx(datos, escenarios, textosIA, escenariosTemp);
    const nombreArchivo = `Informe_${(datos.a_nombre_proyecto || 'Inversion').replace(/[^a-zA-Z0-9]/g, '_')}.docx`;
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition', `attachment; filename="${nombreArchivo}"`);
    res.send(buffer);

  } catch (error) {
    console.error('Error modo directo:', error.message);
    res.status(500).json({ error: error.message });
  }
});

app.listen(PORT, () => {
  console.log(`Servidor corriendo en http://localhost:${PORT}`);
});
