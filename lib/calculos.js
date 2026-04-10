/**
 * Motor de cálculo de KPIs para inversión inmobiliaria
 */

// ========================
// FUNCIONES FISCALES
// ========================

/**
 * IRPF sobre ganancias patrimoniales (tramos 2024)
 * Solo aplica si persona física
 */
function calcularIRPFGanancia(ganancia) {
  if (ganancia <= 0) return 0;
  const tramos = [
    { hasta: 6000, tipo: 0.19 },
    { hasta: 50000, tipo: 0.21 },
    { hasta: 200000, tipo: 0.23 },
    { hasta: 300000, tipo: 0.27 },
    { hasta: Infinity, tipo: 0.28 },
  ];
  let impuesto = 0;
  let restante = ganancia;
  let base = 0;
  for (const tramo of tramos) {
    const anchura = tramo.hasta - base;
    const imponible = Math.min(restante, anchura);
    impuesto += imponible * tramo.tipo;
    restante -= imponible;
    base = tramo.hasta;
    if (restante <= 0) break;
  }
  return impuesto;
}

/**
 * Estimación IIVTNU (plusvalía municipal)
 * Coeficientes máximos RDL 26/2021
 */
function estimarIIVTNU(anos, valorCatastralSuelo) {
  if (!valorCatastralSuelo || valorCatastralSuelo <= 0 || anos <= 0) return 0;
  const coeficientes = [
    { hasta: 1, coef: 0.14 },
    { hasta: 2, coef: 0.13 },
    { hasta: 3, coef: 0.15 },
    { hasta: 4, coef: 0.16 },
    { hasta: 5, coef: 0.17 },
    { hasta: 6, coef: 0.18 },
    { hasta: 10, coef: 0.12 },
    { hasta: 15, coef: 0.10 },
    { hasta: 20, coef: 0.09 },
    { hasta: Infinity, coef: 0.09 },
  ];
  const entry = coeficientes.find(c => anos <= c.hasta);
  const coef = entry ? entry.coef : 0.09;
  const tipoMunicipal = 0.25; // estimación conservadora (máximo legal 30%)
  return Math.round(valorCatastralSuelo * coef * tipoMunicipal);
}

/**
 * IS con posible tipo reducido
 * Empresas nuevas: 15% los dos primeros ejercicios con base > 0
 * Activo circulante vendido antes de 3 años: no hay beneficio fiscal específico en IS,
 * pero si la empresa es de nueva creación (< 2 ejercicios con BI positiva) aplica 15%
 */
function calcularIS(ganancia, datos) {
  if (ganancia <= 0) return 0;
  const esEmpresaNueva = datos.i_empresa_nueva === true || datos.i_empresa_nueva === 'si';
  const tipo = esEmpresaNueva ? 0.15 : 0.25;
  return ganancia * tipo;
}


// ========================
// CÁLCULO PRINCIPAL
// ========================
function calcularKPIs(datos) {
  // ========================
  // BLOQUE COMPRA
  // ========================
  const precioCompra = datos.b_precio_compra || 0;
  const precioEscrituraCompra = datos.b_precio_escritura || precioCompra;
  const itpPorcentaje = datos.b_itp_porcentaje || 7;
  // ITP se calcula sobre el precio de escrituración
  const gastosITP = precioEscrituraCompra * (itpPorcentaje / 100);
  const notaria = datos.b_notaria || Math.round(precioEscrituraCompra * 0.005);
  const registro = datos.b_registro || Math.round(precioEscrituraCompra * 0.005);
  const gestoria = datos.b_gestoria || Math.round(precioEscrituraCompra * 0.005);
  const comisionAgenciaCompra = datos.b_comision_agencia || 0;
  const otrosGastosCompra = datos.b_otros_gastos || 0;

  const gastosCompra = gastosITP + notaria + registro + gestoria + comisionAgenciaCompra + otrosGastosCompra;
  const costeTotalCompra = precioCompra + gastosCompra;

  // ========================
  // BLOQUE REFORMA
  // ========================
  const presupuestoReforma = datos.c_coste_reforma || 0;
  const imprevistosPct = datos.c_imprevistos_porcentaje || 10;
  const costeReforma = presupuestoReforma * (1 + imprevistosPct / 100);
  const mobiliario = datos.c_mobiliario || 0;
  const honorariosProfesionales = datos.c_honorarios_profesionales || 0;
  const licenciasObra = datos.c_licencias || 0;
  const costeTotalReforma = costeReforma + mobiliario + honorariosProfesionales + licenciasObra;

  // ========================
  // INVERSIÓN TOTAL
  // ========================
  const inversionTotal = costeTotalCompra + costeTotalReforma;

  // ========================
  // MODO DE EXPLOTACIÓN
  // ========================
  const modo = datos.d_modo || 'venta_y_alquiler';
  const esAlquiler = modo === 'venta_y_alquiler';
  const anosExplotacion = datos.d_anos_explotacion || datos.d_anos_hasta_venta || 3;
  const anosHastaVenta = datos.d_anos_hasta_venta || anosExplotacion;

  // ========================
  // BLOQUE EXPLOTACIÓN TURÍSTICA
  // ========================
  let ingresoBrutoAnual = 0;
  let gastosOperativosAnual = 0;
  let ingresoNetoAnual = 0;
  let estanciasAnuales = 0;
  let nochesOcupadasAnual = 0;
  let limpiezaAnual = 0;
  let comisionPlataformaAnual = 0;
  let comisionGestoraAnual = 0;

  // Gastos fijos de tenencia (aplican siempre, con o sin alquiler)
  const comunidad = (datos.d_comunidad || 0) * 12;
  const ibi = datos.d_ibi || 0;
  const seguro = datos.d_seguro || 0;
  const suministrosBase = (datos.d_suministros || 0) * 12;
  const mantenimiento = datos.d_mantenimiento || 0;
  const gestion = (datos.d_gestion || 0) * 12;
  const gastosFijosTenenciaAnual = comunidad + ibi + seguro + mantenimiento;

  if (esAlquiler) {
    const precioNoche = datos.d_precio_noche || 0;
    const ocupacionMedia = (datos.d_ocupacion_media || 65) / 100;
    const comisionPlataforma = (datos.d_comision_plataforma || 15) / 100;

    const precioAlta = datos.d_precio_alta || precioNoche;
    const precioBaja = datos.d_precio_baja || precioNoche;
    const mesesAlta = datos.d_meses_alta || 4;
    const mesesBaja = 12 - mesesAlta;

    const nochesAlta = mesesAlta * 30 * ocupacionMedia;
    const nochesBaja = mesesBaja * 30 * ocupacionMedia;
    ingresoBrutoAnual = (nochesAlta * precioAlta) + (nochesBaja * precioBaja);

    nochesOcupadasAnual = 365 * ocupacionMedia;
    estanciasAnuales = Math.ceil(nochesOcupadasAnual / 3);
    limpiezaAnual = estanciasAnuales * (datos.d_limpieza || 0);

    comisionPlataformaAnual = ingresoBrutoAnual * comisionPlataforma;
    const comisionGestoraPct = (datos.d_comision_gestora_pct || 0) / 100;
    comisionGestoraAnual = ingresoBrutoAnual * comisionGestoraPct;

    gastosOperativosAnual = gastosFijosTenenciaAnual + suministrosBase + gestion + limpiezaAnual + comisionPlataformaAnual + comisionGestoraAnual;
    ingresoNetoAnual = ingresoBrutoAnual - gastosOperativosAnual;
  } else {
    // Solo venta: gastos fijos sin ingresos
    gastosOperativosAnual = gastosFijosTenenciaAnual + suministrosBase * 0.3; // suministros mínimos
    ingresoNetoAnual = -gastosOperativosAnual;
  }

  const cashflowMensual = ingresoNetoAnual / 12;
  const ingresosAcumulados = ingresoNetoAnual * anosExplotacion;

  const yieldBruto = inversionTotal > 0 ? (ingresoBrutoAnual / inversionTotal) * 100 : 0;
  const yieldNeto = inversionTotal > 0 ? (ingresoNetoAnual / inversionTotal) * 100 : 0;

  // ========================
  // BLOQUE HIPOTECA
  // ========================
  const modalidadFin = datos.f_modalidad || 'hipoteca';
  const importeHipoteca = modalidadFin === 'hipoteca' ? (datos.f_importe_hipoteca || 0) : 0;
  const tipoInteres = (datos.f_tipo_interes || 3.5) / 100;
  const plazoHipoteca = datos.f_plazo_hipoteca || 20;
  const gastosHipoteca = datos.f_gastos_hipoteca || 0;

  let cuotaMensualHipoteca = 0;
  if (importeHipoteca > 0 && tipoInteres > 0) {
    const r = tipoInteres / 12;
    const n = plazoHipoteca * 12;
    cuotaMensualHipoteca = importeHipoteca * (r * Math.pow(1 + r, n)) / (Math.pow(1 + r, n) - 1);
  }
  const cuotaAnualHipoteca = cuotaMensualHipoteca * 12;

  const capitalPropio = datos.f_capital_propio || (inversionTotal - importeHipoteca);

  const cashflowNetoMensual = cashflowMensual - cuotaMensualHipoteca;
  const cashflowNetoAnual = cashflowNetoMensual * 12;

  // ========================
  // BLOQUE VENTA
  // ========================
  const precioVenta = datos.e_precio_venta || 0;
  const precioEscrituraVenta = datos.e_precio_escritura_venta || precioVenta;
  const comisionVentaPct = (datos.e_comision_venta || 3) / 100;
  const comisionVenta = precioVenta * comisionVentaPct;

  // Plusvalía municipal (IIVTNU): se calcula sobre valor catastral del suelo
  const valorCatastralSuelo = datos.i_valor_catastral_suelo || Math.round(precioEscrituraCompra * 0.25);
  const plusvaliaMunicipal = datos.e_plusvalia_municipal || estimarIIVTNU(anosHastaVenta, valorCatastralSuelo);
  const gastosNotariaVenta = datos.e_gastos_notaria_venta || 0;
  const gastosVentaBase = comisionVenta + plusvaliaMunicipal + gastosNotariaVenta;

  // Cancelación anticipada hipoteca
  const comisionCancelacion = (datos.f_comision_cancelacion || 0.5) / 100;
  const mesesPagados = anosHastaVenta * 12;
  let deudaPendiente = importeHipoteca;
  if (importeHipoteca > 0 && tipoInteres > 0) {
    const r = tipoInteres / 12;
    const n = plazoHipoteca * 12;
    deudaPendiente = importeHipoteca * (Math.pow(1 + r, n) - Math.pow(1 + r, mesesPagados)) / (Math.pow(1 + r, n) - 1);
  }
  const costeCancelacionHipoteca = deudaPendiente * comisionCancelacion;

  // ========================
  // FISCALIDAD
  // ========================
  const vehiculo = datos.f_vehiculo || 'sociedad_limitada';
  const esSociedad = vehiculo === 'sociedad_limitada' || vehiculo === 'sociedad_patrimonial';

  // Ganancia patrimonial FISCAL: sobre precios escriturados, no reales
  // Gastos deducibles: gastos compra escriturados + reforma + gastos venta
  const inversionEscriturada = precioEscrituraCompra + gastosCompra + costeTotalReforma;
  const gananciaFiscal = precioEscrituraVenta - inversionEscriturada;
  // Ganancia real (para el programa de pagos y distribución)
  const gananciaVenta = precioVenta - inversionTotal;

  let impuestoVenta = 0;
  if (gananciaFiscal > 0) {
    if (esSociedad) {
      impuestoVenta = calcularIS(gananciaFiscal, datos);
    } else {
      impuestoVenta = calcularIRPFGanancia(gananciaFiscal);
    }
  }

  // Impuestos sobre rendimientos de explotación
  const tipoImpositivo = esSociedad ? (datos.i_empresa_nueva === 'si' ? 0.15 : 0.25) : 0.25;
  const amortizacionPct = (datos.f_amortizacion || 3) / 100;
  const amortizacionAnual = (precioCompra * 0.5) * amortizacionPct;
  const baseImponibleExplotacion = esAlquiler ? Math.max(0, ingresoNetoAnual - cuotaAnualHipoteca * 0.3 - amortizacionAnual) : 0;
  const impuestoExplotacionAnual = baseImponibleExplotacion * tipoImpositivo;
  const impuestosExplotacionTotal = impuestoExplotacionAnual * anosExplotacion;

  // ========================
  // FEE DE GESTIÓN DEL PROMOTOR
  // ========================
  const feeGestionTipo = datos.i_fee_gestion_tipo || 'ninguno'; // 'ninguno', 'porcentaje', 'fijo'
  const feeGestionPct = (datos.i_fee_gestion_pct || 0) / 100;
  const feeGestionFijo = datos.i_fee_gestion_fijo || 0;
  let feeGestionTotal = 0;
  if (feeGestionTipo === 'porcentaje') {
    // % sobre beneficio bruto de la operación
    feeGestionTotal = Math.max(0, gananciaVenta) * feeGestionPct;
  } else if (feeGestionTipo === 'fijo') {
    feeGestionTotal = feeGestionFijo;
  }

  // ========================
  // RESULTADO FINAL
  // ========================
  const beneficioBruto = precioVenta - inversionTotal + ingresosAcumulados;
  const totalImpuestos = impuestoVenta + impuestosExplotacionTotal;
  const totalGastosVenta = gastosVentaBase + costeCancelacionHipoteca;
  const beneficioNeto = beneficioBruto - totalImpuestos - totalGastosVenta - gastosHipoteca - feeGestionTotal;

  const anosOperacion = anosHastaVenta || 1;
  const ROI = capitalPropio > 0 ? (beneficioNeto / capitalPropio) * 100 : 0;
  const ROIsobreInversion = inversionTotal > 0 ? (beneficioNeto / inversionTotal) * 100 : 0;
  const rentabilidadAnualizada = (Math.pow(1 + Math.max(-0.99, ROIsobreInversion / 100), 1 / anosOperacion) - 1) * 100;

  const multiplicadorCapital = capitalPropio > 0 ? (capitalPropio + beneficioNeto) / capitalPropio : 0;

  // ========================
  // REPARTO EXPLOTACIÓN A INVERSORES
  // ========================
  const esInversores = modalidadFin === 'inversores_fijo' || modalidadFin === 'inversores_variable';
  const reparteExplotacion = esInversores && esAlquiler && datos.i_reparto_explotacion === 'si';
  const comisionPromotorExplot = reparteExplotacion ? (datos.i_comision_promotor_explot || 10) / 100 : 0;
  const numPaquetes = esInversores ? (datos.f_num_paquetes || 0) : 0;
  const importePaquete = esInversores ? (datos.f_importe_paquete || 0) : 0;
  const capitalInversores = numPaquetes * importePaquete;

  // Cashflow neto que llega a inversores por año (después de comisión promotora)
  const cashflowParaInversoresAnual = reparteExplotacion ? cashflowNetoAnual * (1 - comisionPromotorExplot) : 0;
  const cashflowPromotoraAnual = reparteExplotacion ? cashflowNetoAnual * comisionPromotorExplot : 0;
  const cashflowPorPaqueteAnual = numPaquetes > 0 ? cashflowParaInversoresAnual / numPaquetes : 0;

  // ========================
  // PROGRAMA DE PAGOS (año a año)
  // ========================
  const programaPagos = [];
  programaPagos.push({
    ano: 0,
    concepto: 'Desembolso inicial (capital propio)',
    importe: -capitalPropio,
    acumulado: -capitalPropio,
  });

  let acumulado = -capitalPropio;
  for (let a = 1; a <= Math.ceil(anosHastaVenta); a++) {
    const esUltimoAno = a >= anosHastaVenta;
    const fraccion = esUltimoAno ? (anosHastaVenta - Math.floor(anosHastaVenta - 1)) : 1;

    if (esAlquiler) {
      const ingresoAno = Math.round(cashflowNetoAnual * fraccion);
      acumulado += ingresoAno;

      if (reparteExplotacion) {
        const paraInversores = Math.round(cashflowParaInversoresAnual * fraccion);
        const paraPromotora = Math.round(cashflowPromotoraAnual * fraccion);
        programaPagos.push({
          ano: a,
          concepto: 'Cashflow neto: ' + fmtEurSimple(paraInversores) + ' inversores + ' + fmtEurSimple(paraPromotora) + ' promotora (' + Math.round(comisionPromotorExplot*100) + '%)',
          importe: ingresoAno,
          acumulado,
          detalleInversor: numPaquetes > 0 ? Math.round(paraInversores / numPaquetes) : 0,
        });
      } else {
        programaPagos.push({
          ano: a,
          concepto: 'Cashflow neto explotacion' + (importeHipoteca > 0 ? ' (despues de hipoteca)' : ''),
          importe: ingresoAno,
          acumulado,
        });
      }
    } else {
      const gastosAno = -Math.round(gastosOperativosAnual * fraccion) - Math.round(cuotaAnualHipoteca * fraccion);
      acumulado += gastosAno;
      programaPagos.push({
        ano: a,
        concepto: 'Gastos de tenencia' + (importeHipoteca > 0 ? ' + hipoteca' : ''),
        importe: gastosAno,
        acumulado,
      });
    }
  }

  // Año de venta
  const cobroVenta = precioVenta - deudaPendiente - totalGastosVenta - impuestoVenta - feeGestionTotal;
  acumulado += cobroVenta;
  programaPagos.push({
    ano: 'Venta',
    concepto: 'Cobro neto por venta (despues de deuda, gastos, impuestos' + (feeGestionTotal > 0 ? ', fee gestion' : '') + ')',
    importe: Math.round(cobroVenta),
    acumulado: Math.round(acumulado),
  });

  // ========================
  // DISTRIBUCIÓN INVERSORES (si aplica)
  // ========================
  let distribucionInversores = null;
  if (esInversores && numPaquetes > 0 && importePaquete > 0) {
    const precioAcordado = datos.i_precio_venta_acordado || precioVenta;
    const excesoVenta = Math.max(0, precioVenta - precioAcordado);
    const excesoNeto = excesoVenta * (1 - tipoImpositivo);
    const excesoParaInversores = datos.i_exceso_destino === 'inversores';

    // Total cobrado de explotación por cada inversor durante toda la operación
    const totalExplotPorPaquete = reparteExplotacion ? Math.round(cashflowPorPaqueteAnual * anosOperacion) : 0;
    const totalExplotInversores = totalExplotPorPaquete * numPaquetes;

    if (modalidadFin === 'inversores_fijo') {
      const rentFija = (datos.f_rent_fija || 8) / 100;
      const beneficioVentaPorPaquete = importePaquete * rentFija * anosOperacion;
      const excesoInversor = excesoParaInversores ? excesoNeto / numPaquetes : 0;
      const retornoPorPaquete = importePaquete + beneficioVentaPorPaquete + excesoInversor + totalExplotPorPaquete;

      distribucionInversores = {
        tipo: 'fijo',
        numPaquetes, importePaquete,
        capitalTotal: capitalInversores,
        rentFija: rentFija * 100,
        retornoPorPaquete: Math.round(retornoPorPaquete),
        totalRetorno: Math.round(retornoPorPaquete * numPaquetes),
        rentTotalPct: ((retornoPorPaquete / importePaquete - 1) * 100),
        feeGestion: Math.round(feeGestionTotal),
        excesoPromotor: excesoParaInversores ? 0 : Math.round(excesoNeto),
        reparteExplotacion,
        totalExplotPorPaquete,
        totalExplotInversores,
        cashflowPorPaqueteAnual: Math.round(cashflowPorPaqueteAnual),
        comisionPromotoraPct: Math.round(comisionPromotorExplot * 100),
      };
    } else {
      // Variable
      const beneficioVentaRepartible = beneficioNeto - totalExplotInversores * (1 - tipoImpositivo) + feeGestionTotal;
      const partePorPaquete = capitalInversores > 0 ? (importePaquete / capitalInversores) : 0;
      const beneficioVentaPorPaquete = Math.max(0, beneficioVentaRepartible - feeGestionTotal) * partePorPaquete;
      const excesoInversor = excesoParaInversores ? excesoNeto / numPaquetes : 0;
      const retornoPorPaquete = importePaquete + beneficioVentaPorPaquete + excesoInversor + totalExplotPorPaquete;

      distribucionInversores = {
        tipo: 'variable',
        numPaquetes, importePaquete,
        capitalTotal: capitalInversores,
        retornoPorPaquete: Math.round(retornoPorPaquete),
        totalRetorno: Math.round(retornoPorPaquete * numPaquetes),
        rentTotalPct: importePaquete > 0 ? ((retornoPorPaquete / importePaquete - 1) * 100) : 0,
        feeGestion: Math.round(feeGestionTotal),
        excesoPromotor: excesoParaInversores ? 0 : Math.round(excesoNeto),
        reparteExplotacion,
        totalExplotPorPaquete,
        totalExplotInversores,
        cashflowPorPaqueteAnual: Math.round(cashflowPorPaqueteAnual),
        comisionPromotoraPct: Math.round(comisionPromotorExplot * 100),
      };
    }
  }

  return {
    // Compra
    precioCompra, precioEscrituraCompra, gastosITP, gastosCompra, costeTotalCompra,
    // Reforma
    presupuestoReforma, costeTotalReforma,
    // Inversión total
    inversionTotal, capitalPropio, importeHipoteca,
    // Modo
    modo, esAlquiler,
    // Explotación
    ingresoBrutoAnual, gastosOperativosAnual, ingresoNetoAnual,
    cashflowMensual, cashflowNetoMensual, ingresosAcumulados,
    yieldBruto, yieldNeto, estanciasAnuales,
    nochesOcupadasAnual: Math.round(nochesOcupadasAnual),
    gastosFijosTenenciaAnual,
    // Hipoteca
    cuotaMensualHipoteca, cuotaAnualHipoteca, deudaPendiente,
    // Venta
    precioVenta, precioEscrituraVenta, gastosVenta: totalGastosVenta, gananciaVenta, gananciaFiscal,
    plusvaliaMunicipal,
    // Fiscalidad
    vehiculo, esSociedad,
    tipoImpositivo: tipoImpositivo * 100,
    impuestoVenta, impuestosExplotacionTotal, totalImpuestos,
    amortizacionAnual,
    // Fee gestión
    feeGestionTotal,
    // Resultado
    beneficioBruto, beneficioNeto,
    ROI, ROIsobreInversion, rentabilidadAnualizada, multiplicadorCapital,
    anosOperacion,
    // Programa de pagos
    programaPagos,
    distribucionInversores,
  };
}

function calcularEscenarios(datos) {
  const realista = calcularKPIs(datos);

  const datosPesimista = { ...datos };
  datosPesimista.e_precio_venta = (datos.e_precio_venta || 0) * 0.85;
  datosPesimista.d_ocupacion_media = Math.max(0, (datos.d_ocupacion_media || 65) - 20);
  datosPesimista.c_coste_reforma = (datos.c_coste_reforma || 0) * 1.15;
  const pesimista = calcularKPIs(datosPesimista);

  const datosOptimista = { ...datos };
  datosOptimista.e_precio_venta = (datos.e_precio_venta || 0) * 1.10;
  datosOptimista.d_ocupacion_media = Math.min(100, (datos.d_ocupacion_media || 65) + 15);
  datosOptimista.c_imprevistos_porcentaje = 0;
  const optimista = calcularKPIs(datosOptimista);

  return { pesimista, realista, optimista };
}

/**
 * Helper simple para formatear euros en el backend
 */
function fmtEurSimple(num) {
  return new Intl.NumberFormat('es-ES', { style: 'currency', currency: 'EUR', maximumFractionDigits: 0 }).format(num);
}

/**
 * Escenarios temporales: calcula KPIs para diferentes horizontes de venta
 * Devuelve array de { anos, kpis } con 3 escenarios según horizonte
 */
function calcularEscenariosTemporales(datos) {
  const horizonte = datos.g_horizonte || 'corto';
  const esAlquiler = (datos.d_modo || 'venta_y_alquiler') === 'venta_y_alquiler';

  let periodos;
  switch (horizonte) {
    case 'muy_corto':
      periodos = [0, 0.5, 1]; // al acabar obra, +6 meses, +1 año
      break;
    case 'corto':
      periodos = [0, 1, 2];
      break;
    case 'medio':
      periodos = [2, 3, 5];
      break;
    case 'largo':
      periodos = [3, 5, 7];
      break;
    case 'muy_largo':
      periodos = [5, 10, 15];
      break;
    default:
      periodos = [0, 1, 3];
  }

  // Si no hay alquiler, quitar escenarios intermedios sin sentido (todos iguales)
  if (!esAlquiler) {
    periodos = [...new Set(periodos)];
  }

  const etiquetas = periodos.map(p => {
    if (p === 0) return 'Venta al acabar obra';
    if (p < 1) return 'Venta + ' + Math.round(p * 12) + ' meses';
    return 'Venta + ' + p + (p === 1 ? ' año' : ' años');
  });

  const resultados = periodos.map(p => {
    const d = { ...datos };
    d.d_anos_explotacion = Math.max(0.1, p);
    d.d_anos_hasta_venta = Math.max(0.1, p);
    return calcularKPIs(d);
  });

  return { periodos, etiquetas, resultados };
}

module.exports = { calcularKPIs, calcularEscenarios, calcularEscenariosTemporales, calcularIRPFGanancia, estimarIIVTNU };
