/**
 * Generador de informes .docx profesionales
 */
const docx = require('docx');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, AlignmentType, HeadingLevel, BorderStyle, ShadingType,
  PageBreak, TabStopPosition, TabStopType, TableLayoutType,
  VerticalAlign, convertInchesToTwip, ImageRun,
} = docx;

// ================================
// Paleta de colores
// ================================
const COLORS = {
  primary: '1B3A5C',
  secondary: '2E6DA4',
  accent: '3B82F6',
  success: '16A34A',
  warning: 'D97706',
  danger: 'DC2626',
  white: 'FFFFFF',
  lightGray: 'F3F4F6',
  mediumGray: 'E5E7EB',
  darkGray: '374151',
  text: '1F2937',
  textLight: '6B7280',
};

// ================================
// Helpers de formato
// ================================
function fmt(num) {
  if (num === null || num === undefined || isNaN(num)) return '0';
  return new Intl.NumberFormat('es-ES', { maximumFractionDigits: 2 }).format(num);
}

function fmtEur(num) {
  if (num === null || num === undefined || isNaN(num)) return '0 \u20AC';
  return new Intl.NumberFormat('es-ES', { style: 'currency', currency: 'EUR', maximumFractionDigits: 0 }).format(num);
}

function fmtPct(num) {
  if (num === null || num === undefined || isNaN(num)) return '0%';
  return fmt(num) + '%';
}

// ================================
// Componentes de documento
// ================================

function crearPortada(datos, kpis) {
  const fecha = new Date().toLocaleDateString('es-ES', { year: 'numeric', month: 'long', day: 'numeric' });
  return [
    new Paragraph({ spacing: { before: 4000 } }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 200 },
      children: [
        new TextRun({ text: 'INFORME DE VIABILIDAD', font: 'Calibri', size: 52, bold: true, color: COLORS.primary }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 100 },
      children: [
        new TextRun({ text: 'INVERSI\u00D3N INMOBILIARIA', font: 'Calibri', size: 40, bold: true, color: COLORS.secondary }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 600 },
      border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: COLORS.secondary } },
      children: [new TextRun({ text: ' ', size: 20 })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 200 },
      children: [
        new TextRun({ text: datos.a_nombre_proyecto || 'Proyecto de Inversi\u00F3n', font: 'Calibri', size: 36, color: COLORS.primary }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 100 },
      children: [
        new TextRun({ text: [datos.a_direccion, datos.a_localidad, datos.a_provincia].filter(Boolean).join(', ') || '', font: 'Calibri', size: 22, color: COLORS.textLight }),
      ],
    }),
    new Paragraph({ spacing: { before: 800 } }),
    crearTarjetaKPI('Inversi\u00F3n Total', fmtEur(kpis.inversionTotal)),
    new Paragraph({ spacing: { before: 200 } }),
    crearTarjetaKPI('ROI Estimado', fmtPct(kpis.ROIsobreInversion)),
    new Paragraph({ spacing: { before: 200 } }),
    crearTarjetaKPI('Beneficio Neto', fmtEur(kpis.beneficioNeto)),
    new Paragraph({ spacing: { before: 1200 } }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [
        new TextRun({ text: fecha, font: 'Calibri', size: 20, color: COLORS.textLight }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 200 },
      children: [
        new TextRun({ text: datos.g_nombre_inversor ? `Preparado para: ${datos.g_nombre_inversor}` : '', font: 'Calibri', size: 20, color: COLORS.textLight }),
      ],
    }),
  ];
}

function crearTarjetaKPI(label, valor) {
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    layout: TableLayoutType.FIXED,
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: 100, type: WidthType.PERCENTAGE },
            shading: { type: ShadingType.SOLID, color: COLORS.primary },
            verticalAlign: VerticalAlign.CENTER,
            margins: { top: 150, bottom: 150, left: 200, right: 200 },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 40 },
                children: [
                  new TextRun({ text: label.toUpperCase(), font: 'Calibri', size: 18, color: COLORS.mediumGray, bold: true }),
                ],
              }),
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({ text: valor, font: 'Calibri', size: 32, bold: true, color: COLORS.white }),
                ],
              }),
            ],
          }),
        ],
      }),
    ],
  });
}

function crearTituloSeccion(numero, titulo) {
  return [
    new Paragraph({
      spacing: { before: 400, after: 200 },
      border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: COLORS.secondary } },
      children: [
        new TextRun({ text: `${numero}. `, font: 'Calibri', size: 28, bold: true, color: COLORS.secondary }),
        new TextRun({ text: titulo, font: 'Calibri', size: 28, bold: true, color: COLORS.primary }),
      ],
    }),
  ];
}

function crearSubtitulo(texto) {
  return new Paragraph({
    spacing: { before: 300, after: 100 },
    children: [
      new TextRun({ text: texto, font: 'Calibri', size: 22, bold: true, color: COLORS.primary }),
    ],
  });
}

function crearParrafo(texto) {
  return new Paragraph({
    spacing: { after: 150 },
    children: [
      new TextRun({ text: texto || '', font: 'Calibri', size: 21, color: COLORS.text }),
    ],
  });
}

function crearParrafosDesdeTexto(texto) {
  if (!texto) return [crearParrafo('')];
  return texto.split('\n').filter(p => p.trim()).map(p => crearParrafo(p.trim()));
}

function crearCajaAlerta(texto, tipo) {
  const colores = {
    ok: COLORS.success,
    atencion: COLORS.warning,
    critico: COLORS.danger,
  };
  const color = colores[tipo] || COLORS.secondary;

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    layout: TableLayoutType.FIXED,
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: 3, type: WidthType.PERCENTAGE },
            shading: { type: ShadingType.SOLID, color: color },
            children: [new Paragraph('')],
          }),
          new TableCell({
            width: { size: 97, type: WidthType.PERCENTAGE },
            shading: { type: ShadingType.SOLID, color: 'FEF9EF' },
            margins: { top: 120, bottom: 120, left: 200, right: 200 },
            children: [
              new Paragraph({
                children: [
                  new TextRun({ text: texto, font: 'Calibri', size: 20, color: COLORS.text }),
                ],
              }),
            ],
          }),
        ],
      }),
    ],
  });
}

function crearTablaEscenarios(escenarios) {
  const { pesimista, realista, optimista } = escenarios;

  const filas = [
    ['KPI', 'Pesimista', 'Realista', 'Optimista'],
    ['Inversi\u00F3n Total', fmtEur(pesimista.inversionTotal), fmtEur(realista.inversionTotal), fmtEur(optimista.inversionTotal)],
    ['Ingreso Bruto Anual', fmtEur(pesimista.ingresoBrutoAnual), fmtEur(realista.ingresoBrutoAnual), fmtEur(optimista.ingresoBrutoAnual)],
    ['Ingreso Neto Anual', fmtEur(pesimista.ingresoNetoAnual), fmtEur(realista.ingresoNetoAnual), fmtEur(optimista.ingresoNetoAnual)],
    ['Cashflow Mensual', fmtEur(pesimista.cashflowNetoMensual), fmtEur(realista.cashflowNetoMensual), fmtEur(optimista.cashflowNetoMensual)],
    ['Yield Bruto', fmtPct(pesimista.yieldBruto), fmtPct(realista.yieldBruto), fmtPct(optimista.yieldBruto)],
    ['Yield Neto', fmtPct(pesimista.yieldNeto), fmtPct(realista.yieldNeto), fmtPct(optimista.yieldNeto)],
    ['Precio Venta', fmtEur(pesimista.precioVenta), fmtEur(realista.precioVenta), fmtEur(optimista.precioVenta)],
    ['Beneficio Bruto', fmtEur(pesimista.beneficioBruto), fmtEur(realista.beneficioBruto), fmtEur(optimista.beneficioBruto)],
    ['Impuestos Totales', fmtEur(pesimista.totalImpuestos), fmtEur(realista.totalImpuestos), fmtEur(optimista.totalImpuestos)],
    ['Beneficio Neto', fmtEur(pesimista.beneficioNeto), fmtEur(realista.beneficioNeto), fmtEur(optimista.beneficioNeto)],
    ['ROI sobre Capital', fmtPct(pesimista.ROI), fmtPct(realista.ROI), fmtPct(optimista.ROI)],
    ['ROI sobre Inversi\u00F3n', fmtPct(pesimista.ROIsobreInversion), fmtPct(realista.ROIsobreInversion), fmtPct(optimista.ROIsobreInversion)],
    ['Rent. Anualizada', fmtPct(pesimista.rentabilidadAnualizada), fmtPct(realista.rentabilidadAnualizada), fmtPct(optimista.rentabilidadAnualizada)],
    ['Multiplicador Capital', fmt(pesimista.multiplicadorCapital) + 'x', fmt(realista.multiplicadorCapital) + 'x', fmt(optimista.multiplicadorCapital) + 'x'],
  ];

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    layout: TableLayoutType.FIXED,
    rows: filas.map((fila, i) => {
      const esHeader = i === 0;
      return new TableRow({
        tableHeader: esHeader,
        children: fila.map((celda, j) => {
          const esPrimeraCol = j === 0;
          let bgColor = i % 2 === 0 ? COLORS.white : COLORS.lightGray;
          if (esHeader) bgColor = COLORS.primary;

          return new TableCell({
            width: { size: j === 0 ? 30 : 23, type: WidthType.PERCENTAGE },
            shading: { type: ShadingType.SOLID, color: bgColor },
            verticalAlign: VerticalAlign.CENTER,
            margins: { top: 60, bottom: 60, left: 100, right: 100 },
            children: [
              new Paragraph({
                alignment: esPrimeraCol ? AlignmentType.LEFT : AlignmentType.CENTER,
                children: [
                  new TextRun({
                    text: celda,
                    font: 'Calibri',
                    size: esHeader ? 19 : 19,
                    bold: esHeader || esPrimeraCol,
                    color: esHeader ? COLORS.white : COLORS.text,
                  }),
                ],
              }),
            ],
          });
        }),
      });
    }),
  });
}

function crearTablaDesglose(titulo, filas) {
  const rows = [
    // Header
    new TableRow({
      tableHeader: true,
      children: [
        new TableCell({
          width: { size: 65, type: WidthType.PERCENTAGE },
          shading: { type: ShadingType.SOLID, color: COLORS.secondary },
          margins: { top: 60, bottom: 60, left: 120, right: 120 },
          children: [new Paragraph({ children: [new TextRun({ text: 'Concepto', font: 'Calibri', size: 19, bold: true, color: COLORS.white })] })],
        }),
        new TableCell({
          width: { size: 35, type: WidthType.PERCENTAGE },
          shading: { type: ShadingType.SOLID, color: COLORS.secondary },
          margins: { top: 60, bottom: 60, left: 120, right: 120 },
          children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: 'Importe', font: 'Calibri', size: 19, bold: true, color: COLORS.white })] })],
        }),
      ],
    }),
    // Data rows
    ...filas.map(([concepto, valor, esTotal], i) => {
      const bg = esTotal ? COLORS.primary : (i % 2 === 0 ? COLORS.lightGray : COLORS.white);
      const textColor = esTotal ? COLORS.white : COLORS.text;
      return new TableRow({
        children: [
          new TableCell({
            shading: { type: ShadingType.SOLID, color: bg },
            margins: { top: 50, bottom: 50, left: 120, right: 120 },
            children: [new Paragraph({ children: [new TextRun({ text: concepto, font: 'Calibri', size: 19, bold: esTotal, color: textColor })] })],
          }),
          new TableCell({
            shading: { type: ShadingType.SOLID, color: bg },
            margins: { top: 50, bottom: 50, left: 120, right: 120 },
            children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: valor, font: 'Calibri', size: 19, bold: esTotal, color: textColor })] })],
          }),
        ],
      });
    }),
  ];

  return [
    crearSubtitulo(titulo),
    new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, layout: TableLayoutType.FIXED, rows }),
  ];
}

function crearTablaRiesgos(riesgos) {
  if (!riesgos || !Array.isArray(riesgos)) return [crearParrafo('No se han identificado riesgos espec\u00EDficos.')];

  const headerRow = new TableRow({
    tableHeader: true,
    children: ['Riesgo', 'Probabilidad', 'Impacto', 'Mitigaci\u00F3n'].map((h, j) => {
      return new TableCell({
        width: { size: j === 0 ? 25 : j === 3 ? 35 : 15, type: WidthType.PERCENTAGE },
        shading: { type: ShadingType.SOLID, color: COLORS.primary },
        margins: { top: 60, bottom: 60, left: 100, right: 100 },
        children: [new Paragraph({ children: [new TextRun({ text: h, font: 'Calibri', size: 19, bold: true, color: COLORS.white })] })],
      });
    }),
  });

  const dataRows = riesgos.map((riesgo, i) => {
    const bg = i % 2 === 0 ? COLORS.lightGray : COLORS.white;
    return new TableRow({
      children: [
        [riesgo.riesgo || riesgo.nombre || '', false],
        [riesgo.probabilidad || '', false],
        [riesgo.impacto || '', false],
        [riesgo.mitigacion || '', false],
      ].map(([text]) => {
        return new TableCell({
          shading: { type: ShadingType.SOLID, color: bg },
          margins: { top: 50, bottom: 50, left: 100, right: 100 },
          children: [new Paragraph({ children: [new TextRun({ text, font: 'Calibri', size: 18, color: COLORS.text })] })],
        });
      }),
    });
  });

  return [
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      layout: TableLayoutType.FIXED,
      rows: [headerRow, ...dataRows],
    }),
  ];
}

function crearProgramaPagos(datos, kpis) {
  const elements = [];
  const modalidad = datos.f_modalidad || 'hipoteca';
  const modalLabels = { hipoteca: 'con hipoteca', fondos_propios: 'fondos propios', inversores_fijo: 'con inversores (% fijo)', inversores_variable: 'con inversores (% variable)' };
  const modo = kpis.esAlquiler ? 'alquiler tur\u00EDstico + venta' : 'solo venta';

  elements.push(crearCajaAlerta('Operaci\u00F3n ' + (modalLabels[modalidad] || modalidad) + ' \u2014 ' + modo + ' \u2014 ' + kpis.anosOperacion + ' a\u00F1os', 'atencion'));
  elements.push(new Paragraph({ spacing: { before: 200 } }));

  // Datos de escrituración
  if (kpis.precioEscrituraCompra && kpis.precioEscrituraCompra !== kpis.precioCompra) {
    elements.push(...crearTablaDesglose('Precios reales vs. escrituraci\u00F3n', [
      ['Precio real de compra', fmtEur(kpis.precioCompra)],
      ['Precio escrituraci\u00F3n compra', fmtEur(kpis.precioEscrituraCompra)],
      ['Precio real de venta objetivo', fmtEur(kpis.precioVenta)],
      ['Precio escrituraci\u00F3n venta', fmtEur(kpis.precioEscrituraVenta)],
      ['Ganancia fiscal (sobre escrituraci\u00F3n)', fmtEur(kpis.gananciaFiscal), true],
      ['Ganancia real', fmtEur(kpis.gananciaVenta)],
    ]));
    elements.push(new Paragraph({ spacing: { before: 200 } }));
  }

  // Tabla programa de pagos
  if (kpis.programaPagos && kpis.programaPagos.length > 0) {
    elements.push(crearSubtitulo('Programa de pagos a\u00F1o a a\u00F1o'));

    const filas = [
      ['A\u00F1o', 'Concepto', 'Importe', 'Acumulado'],
      ...kpis.programaPagos.map(pp => [
        String(pp.ano),
        pp.concepto,
        fmtEur(pp.importe),
        fmtEur(pp.acumulado),
      ]),
    ];

    const tabla = new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      layout: TableLayoutType.FIXED,
      rows: filas.map((fila, i) => {
        const esHeader = i === 0;
        const esVenta = i > 0 && kpis.programaPagos[i - 1] && kpis.programaPagos[i - 1].ano === 'Venta';
        return new TableRow({
          tableHeader: esHeader,
          children: fila.map((celda, j) => {
            let bgColor = i % 2 === 0 ? COLORS.white : COLORS.lightGray;
            if (esHeader) bgColor = COLORS.primary;
            if (esVenta) bgColor = COLORS.primary;
            const textColor = (esHeader || esVenta) ? COLORS.white : COLORS.text;
            return new TableCell({
              width: { size: j === 1 ? 40 : 20, type: WidthType.PERCENTAGE },
              shading: { type: ShadingType.SOLID, color: bgColor },
              verticalAlign: VerticalAlign.CENTER,
              margins: { top: 50, bottom: 50, left: 80, right: 80 },
              children: [
                new Paragraph({
                  alignment: j >= 2 ? AlignmentType.RIGHT : AlignmentType.LEFT,
                  children: [
                    new TextRun({ text: celda, font: 'Calibri', size: 18, bold: esHeader || esVenta || j === 0, color: textColor }),
                  ],
                }),
              ],
            });
          }),
        });
      }),
    });
    elements.push(tabla);
  }

  // Distribución inversores
  if (kpis.distribucionInversores) {
    const d = kpis.distribucionInversores;
    elements.push(new Paragraph({ spacing: { before: 300 } }));
    elements.push(crearSubtitulo('Distribuci\u00F3n a inversores'));

    const filasInv = [
      ['Capital total captado', fmtEur(d.capitalTotal)],
      ['N\u00FAmero de paquetes', d.numPaquetes + ' x ' + fmtEur(d.importePaquete)],
    ];

    if (d.reparteExplotacion) {
      filasInv.push(['Cashflow anual por paquete (explotaci\u00F3n)', fmtEur(d.cashflowPorPaqueteAnual)]);
      filasInv.push(['Total explotaci\u00F3n por paquete (' + kpis.anosOperacion + ' a\u00F1os)', fmtEur(d.totalExplotPorPaquete)]);
      filasInv.push(['Comisi\u00F3n promotora sobre cashflow', d.comisionPromotoraPct + '%']);
    }

    filasInv.push(['Retorno total por paquete', fmtEur(d.retornoPorPaquete)]);
    filasInv.push(['Rentabilidad total inversor', fmt(d.rentTotalPct) + '%']);
    filasInv.push(['Fee de gesti\u00F3n promotor', fmtEur(d.feeGestion)]);

    if (d.excesoPromotor > 0) {
      filasInv.push(['Exceso venta para promotores', fmtEur(d.excesoPromotor)]);
    }

    elements.push(...crearTablaDesglose('', filasInv.map((f, i) => [f[0], f[1], i === filasInv.length - 3])));

    // Nota del modelo
    const modeloTexto = d.tipo === 'fijo'
      ? 'Modelo de rentabilidad fija: ' + d.rentFija + '% anual sobre capital aportado. El inversor recibe ' + fmtEur(d.retornoPorPaquete) + ' por cada paquete de ' + fmtEur(d.importePaquete) + '.'
      : 'Modelo de rentabilidad variable: el retorno depende del precio real de venta. El inversor participa proporcionalmente en el beneficio neto de la operaci\u00F3n.';
    elements.push(new Paragraph({ spacing: { before: 100 } }));
    elements.push(crearCajaAlerta(modeloTexto, d.rentTotalPct > 15 ? 'ok' : d.rentTotalPct > 5 ? 'atencion' : 'critico'));
  }

  // Fiscalidad resumen
  elements.push(new Paragraph({ spacing: { before: 300 } }));
  elements.push(crearSubtitulo('Resumen fiscal'));
  const fiscalRows = [
    ['Impuesto sobre beneficio de venta (IS/IRPF)', fmtEur(kpis.impuestoVenta)],
    ['Impuestos explotaci\u00F3n (' + kpis.anosOperacion + ' a\u00F1os)', fmtEur(kpis.impuestosExplotacionTotal)],
    ['Plusval\u00EDa municipal (IIVTNU)', fmtEur(kpis.plusvaliaMunicipal)],
  ];
  if (kpis.feeGestionTotal > 0) {
    fiscalRows.push(['Fee gesti\u00F3n promotor', fmtEur(kpis.feeGestionTotal)]);
  }
  fiscalRows.push(['TOTAL CARGAS FISCALES Y FEES', fmtEur(kpis.totalImpuestos + kpis.feeGestionTotal), true]);
  elements.push(...crearTablaDesglose('', fiscalRows));

  return elements;
}

function crearProcesoInversion(datos, kpis) {
  const modalidad = datos.f_modalidad || 'hipoteca';
  if (!modalidad.startsWith('inversores')) return [];
  const d = kpis.distribucionInversores;
  if (!d) return [];

  const elements = [];
  const importePaq = d.importePaquete;
  const numPaq = d.numPaquetes;
  const anosOp = kpis.anosOperacion;
  const mesesObra = datos.c_duracion_obra || 3;
  const esAlquiler = kpis.esAlquiler;
  const reparteExplot = d.reparteExplotacion;
  const nombreProyecto = datos.a_nombre_proyecto || 'el proyecto';
  const ubicacion = [datos.a_localidad, datos.a_provincia].filter(Boolean).join(', ') || '';
  const vehiculo = datos.f_vehiculo === 'sociedad_limitada' ? 'Sociedad Limitada' : datos.f_vehiculo === 'sociedad_patrimonial' ? 'Sociedad Patrimonial' : 'la sociedad promotora';

  // Titulo
  elements.push(...crearTituloSeccion('VII', 'Proceso de Inversi\u00F3n \u2014 Informaci\u00F3n para el Inversor'));

  // 1. Resumen de la oportunidad
  elements.push(crearSubtitulo('1. Resumen de la oportunidad'));
  elements.push(crearParrafo(
    'Se ofrece la participaci\u00F3n en la operaci\u00F3n inmobiliaria \u00AB' + nombreProyecto + '\u00BB' +
    (ubicacion ? ' ubicada en ' + ubicacion : '') +
    '. La inversi\u00F3n se estructura mediante pr\u00E9stamos a ' + vehiculo +
    ', promotora del proyecto, garantizados con el valor del inmueble objeto de la operaci\u00F3n.'
  ));
  elements.push(crearParrafo(
    'El proyecto contempla la adquisici\u00F3n del activo, su reforma' +
    (esAlquiler ? ', la explotaci\u00F3n tur\u00EDstica durante el periodo de tenencia' : '') +
    ' y su posterior venta. La inversi\u00F3n total estimada es de ' + fmtEur(kpis.inversionTotal) +
    ' y el precio de venta objetivo es de ' + fmtEur(kpis.precioVenta) + '.'
  ));

  // 2. Ficha del paquete
  elements.push(new Paragraph({ spacing: { before: 200 } }));
  elements.push(crearSubtitulo('2. Ficha del paquete de inversi\u00F3n'));

  const fichaRows = [
    ['Importe por paquete', fmtEur(importePaq)],
    ['N\u00FAmero total de paquetes', String(numPaq)],
    ['Capital total del proyecto', fmtEur(d.capitalTotal)],
    ['Plazo estimado de la operaci\u00F3n', anosOp + (anosOp === 1 ? ' a\u00F1o' : ' a\u00F1os')],
    ['Garant\u00EDa', 'Valor del inmueble (tasaci\u00F3n estimada: ' + fmtEur(kpis.precioVenta) + ')'],
    ['Naturaleza jur\u00EDdica', 'Pr\u00E9stamo a ' + vehiculo],
    ['Cancelaci\u00F3n anticipada', 'No permitida por parte del inversor'],
  ];

  if (d.tipo === 'fijo') {
    fichaRows.push(['Rentabilidad ofrecida', d.rentFija + '% anual fijo sobre capital aportado']);
    fichaRows.push(['Retorno total estimado por paquete', fmtEur(d.retornoPorPaquete)]);
  } else {
    fichaRows.push(['Rentabilidad', 'Variable seg\u00FAn precio real de venta']);
    fichaRows.push(['Retorno estimado por paquete', fmtEur(d.retornoPorPaquete) + ' (escenario realista)']);
  }

  elements.push(...crearTablaDesglose('', fichaRows));

  // 3. Calendario de la operación
  elements.push(new Paragraph({ spacing: { before: 300 } }));
  elements.push(crearSubtitulo('3. Calendario estimado de la operaci\u00F3n'));

  const calendario = [];
  calendario.push(['Mes 0', 'Aportaci\u00F3n del inversor', 'Desembolso de ' + fmtEur(importePaq)]);
  calendario.push(['Mes 0-1', 'Compra del inmueble', 'Firma de escritura y adquisici\u00F3n']);
  calendario.push(['Mes 1-' + (mesesObra + 1), 'Reforma y adecuaci\u00F3n', 'Duraci\u00F3n estimada: ' + mesesObra + ' meses']);

  if (esAlquiler) {
    const mesInicioExplot = mesesObra + 1;
    const mesFinExplot = Math.round(anosOp * 12);
    calendario.push(['Mes ' + mesInicioExplot + '-' + mesFinExplot, 'Explotaci\u00F3n tur\u00EDstica', 'Alquiler vacacional en plataformas']);

    if (reparteExplot) {
      for (let a = 1; a <= Math.ceil(anosOp); a++) {
        const mesReparto = mesInicioExplot + (a * 12);
        calendario.push(['Mes ~' + Math.min(mesReparto, mesFinExplot), 'Reparto anual (a\u00F1o ' + a + ')', 'Cobro estimado: ' + fmtEur(d.cashflowPorPaqueteAnual) + '/paquete']);
      }
    }

    calendario.push(['Mes ~' + mesFinExplot, 'Puesta en venta del activo', 'Comercializaci\u00F3n del inmueble reformado']);
  } else {
    calendario.push(['Mes ' + (mesesObra + 1) + '+', 'Puesta en venta', 'Comercializaci\u00F3n del inmueble reformado']);
  }
  calendario.push(['Venta', 'Devoluci\u00F3n al inversor', 'Capital + beneficio = ' + fmtEur(d.retornoPorPaquete) + '/paquete']);

  // Tabla calendario
  const calHeaders = ['Momento', 'Hito', 'Detalle'];
  const calTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    layout: TableLayoutType.FIXED,
    rows: [
      new TableRow({
        tableHeader: true,
        children: calHeaders.map((h, j) => new TableCell({
          width: { size: j === 0 ? 18 : j === 1 ? 30 : 52, type: WidthType.PERCENTAGE },
          shading: { type: ShadingType.SOLID, color: COLORS.secondary },
          margins: { top: 50, bottom: 50, left: 80, right: 80 },
          children: [new Paragraph({ children: [new TextRun({ text: h, font: 'Calibri', size: 18, bold: true, color: COLORS.white })] })],
        })),
      }),
      ...calendario.map((row, i) => {
        const esVenta = row[0] === 'Venta';
        const bg = esVenta ? COLORS.primary : (i % 2 === 0 ? COLORS.lightGray : COLORS.white);
        const tc = esVenta ? COLORS.white : COLORS.text;
        return new TableRow({
          children: row.map((celda, j) => new TableCell({
            shading: { type: ShadingType.SOLID, color: bg },
            margins: { top: 50, bottom: 50, left: 80, right: 80 },
            children: [new Paragraph({ children: [new TextRun({ text: celda, font: 'Calibri', size: 17, bold: esVenta || j === 0, color: tc })] })],
          })),
        });
      }),
    ],
  });
  elements.push(calTable);

  // 4. Cómo recibe el dinero el inversor
  elements.push(new Paragraph({ spacing: { before: 300 } }));
  elements.push(crearSubtitulo('4. C\u00F3mo recibe el dinero el inversor'));

  if (esAlquiler && reparteExplot) {
    elements.push(crearParrafo(
      'El inversor recibe ingresos en dos v\u00EDas:'
    ));
    elements.push(crearParrafo(
      'a) Reparto anual de beneficios de explotaci\u00F3n: Una vez al a\u00F1o, se distribuye el beneficio neto del alquiler tur\u00EDstico entre los inversores proporcionalmente a su aportaci\u00F3n. ' +
      'La promotora retiene un ' + (d.comisionPromotoraPct || 10) + '% como comisi\u00F3n de gesti\u00F3n. ' +
      'Estimaci\u00F3n anual por paquete: ' + fmtEur(d.cashflowPorPaqueteAnual) + '.'
    ));
    elements.push(crearParrafo(
      'b) Devoluci\u00F3n del capital + beneficio fijo a la venta: Al producirse la venta del inmueble, se devuelve \u00EDntegramente el capital prestado (' + fmtEur(importePaq) + ') ' +
      'm\u00E1s el beneficio fijo pactado' + (d.tipo === 'fijo' ? ' del ' + d.rentFija + '% anual' : '') + '. ' +
      'Los importes ya cobrados por explotaci\u00F3n se descuentan del retorno final. ' +
      'Retorno total estimado por paquete: ' + fmtEur(d.retornoPorPaquete) + '.'
    ));
  } else {
    elements.push(crearParrafo(
      'El inversor recibe un \u00FAnico pago al producirse la venta del inmueble. ' +
      'Se devuelve \u00EDntegramente el capital prestado (' + fmtEur(importePaq) + ') m\u00E1s el beneficio ' +
      (d.tipo === 'fijo' ? 'fijo pactado del ' + d.rentFija + '% anual sobre el capital aportado' : 'variable seg\u00FAn el precio real de venta') + '. ' +
      'Retorno total estimado por paquete: ' + fmtEur(d.retornoPorPaquete) + '.'
    ));
  }

  // Ejemplo numerico
  elements.push(new Paragraph({ spacing: { before: 200 } }));
  elements.push(crearSubtitulo('5. Ejemplo num\u00E9rico por paquete de ' + fmtEur(importePaq)));

  const ejemploRows = [
    ['Capital aportado', fmtEur(importePaq)],
  ];
  if (esAlquiler && reparteExplot) {
    const totalExplot = d.totalExplotPorPaquete || 0;
    for (let a = 1; a <= Math.ceil(anosOp); a++) {
      ejemploRows.push(['Cobro explotaci\u00F3n a\u00F1o ' + a, fmtEur(d.cashflowPorPaqueteAnual)]);
    }
    ejemploRows.push(['Subtotal cobrado por explotaci\u00F3n', fmtEur(totalExplot)]);
    const cobroVenta = d.retornoPorPaquete - totalExplot;
    ejemploRows.push(['Cobro a la venta (capital + benef. - explotaci\u00F3n ya cobrada)', fmtEur(Math.round(cobroVenta))]);
  } else {
    ejemploRows.push(['Cobro a la venta', fmtEur(d.retornoPorPaquete)]);
  }
  ejemploRows.push(['TOTAL RECIBIDO', fmtEur(d.retornoPorPaquete), true]);
  ejemploRows.push(['BENEFICIO NETO DEL INVERSOR', fmtEur(d.retornoPorPaquete - importePaq), true]);

  elements.push(...crearTablaDesglose('', ejemploRows));

  // 6. Garantías
  elements.push(new Paragraph({ spacing: { before: 300 } }));
  elements.push(crearSubtitulo('6. Garant\u00EDas'));
  elements.push(crearParrafo(
    'El pr\u00E9stamo queda garantizado con el valor del inmueble objeto de la operaci\u00F3n. ' +
    'El valor estimado de venta del activo una vez reformado es de ' + fmtEur(kpis.precioVenta) + ', ' +
    'lo que supone una cobertura del ' + fmt(kpis.precioVenta / d.capitalTotal * 100) + '% sobre el capital total captado de los inversores (' + fmtEur(d.capitalTotal) + '). ' +
    'En caso de que la venta no se produjera en el plazo estimado, la sociedad promotora mantendr\u00E1 la explotaci\u00F3n del activo hasta su venta, continuando la distribuci\u00F3n de beneficios de explotaci\u00F3n a los inversores.'
  ));

  // 7. Disclaimer
  elements.push(new Paragraph({ spacing: { before: 300 } }));
  elements.push(crearCajaAlerta(
    'AVISO LEGAL: Las proyecciones econ\u00F3micas incluidas en este documento son estimaciones basadas en hip\u00F3tesis de mercado y no constituyen garant\u00EDa de rentabilidad. ' +
    'La inversi\u00F3n inmobiliaria conlleva riesgos inherentes, incluyendo la posibilidad de p\u00E9rdida parcial del capital invertido. ' +
    'Los plazos indicados son estimaciones y pueden verse alterados por circunstancias de mercado, retrasos en obra o en la venta. ' +
    'Se recomienda al inversor consultar con asesores financieros y legales independientes antes de formalizar su participaci\u00F3n. ' +
    'El contrato de pr\u00E9stamo deber\u00E1 formalizarse ante notario para su plena eficacia.',
    'atencion'
  ));

  return elements;
}

function crearContratoInversor(datos, kpis) {
  const modalidad = datos.f_modalidad || 'hipoteca';
  if (!modalidad.startsWith('inversores')) return [];
  const d = kpis.distribucionInversores;
  if (!d) return [];

  const elements = [];
  const vehiculo = datos.f_vehiculo === 'sociedad_limitada' ? 'Sociedad Limitada' : datos.f_vehiculo === 'sociedad_patrimonial' ? 'Sociedad Patrimonial' : 'la sociedad';
  const nombreProyecto = datos.a_nombre_proyecto || 'el proyecto';
  const ubicacion = [datos.a_direccion, datos.a_localidad, datos.a_provincia].filter(Boolean).join(', ') || 'la ubicaci\u00F3n del inmueble';
  const anosOp = kpis.anosOperacion;
  const esAlquiler = kpis.esAlquiler;
  const reparteExplot = d.reparteExplotacion;

  elements.push(new Paragraph({ children: [new PageBreak()] }));
  elements.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 600, after: 400 },
    children: [
      new TextRun({ text: 'CONTRATO DE PR\u00C9STAMO PARTICIPATIVO', font: 'Calibri', size: 30, bold: true, color: COLORS.primary }),
    ],
  }));
  elements.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 600 },
    children: [
      new TextRun({ text: 'Modelo orientativo \u2014 Debe ser revisado por asesor legal', font: 'Calibri', size: 18, italics: true, color: COLORS.textLight }),
    ],
  }));

  const clausulas = [
    {
      titulo: 'PRIMERA. \u2014 PARTES',
      texto: 'De una parte, _________________________ (en adelante, "el PRESTAMISTA"), con NIF _____________, domiciliado en _________________________.\n\n' +
        'De otra parte, _________________________ ' + vehiculo + ' (en adelante, "la PRESTATARIA"), con CIF _____________, domiciliada en _________________________, representada por _________________________ en calidad de administrador/a.',
    },
    {
      titulo: 'SEGUNDA. \u2014 OBJETO',
      texto: 'El PRESTAMISTA concede a la PRESTATARIA un pr\u00E9stamo por importe de ' + fmtEur(d.importePaquete) + ' (en adelante, "el Pr\u00E9stamo"), destinado a la financiaci\u00F3n parcial de la operaci\u00F3n inmobiliaria denominada \u00AB' + nombreProyecto + '\u00BB, consistente en la adquisici\u00F3n, reforma' + (esAlquiler ? ', explotaci\u00F3n tur\u00EDstica' : '') + ' y posterior venta del inmueble sito en ' + ubicacion + '.',
    },
    {
      titulo: 'TERCERA. \u2014 IMPORTE Y DESEMBOLSO',
      texto: 'El importe del Pr\u00E9stamo asciende a ' + fmtEur(d.importePaquete) + ', que ser\u00E1 desembolsado \u00EDntegramente por el PRESTAMISTA en la cuenta bancaria de la PRESTATARIA en el momento de la firma del presente contrato.\n\nEl capital total del proyecto se estructura en ' + d.numPaquetes + ' paquetes de ' + fmtEur(d.importePaquete) + ' cada uno, siendo el capital total captado de ' + fmtEur(d.capitalTotal) + '.',
    },
    {
      titulo: 'CUARTA. \u2014 PLAZO',
      texto: 'El plazo estimado del Pr\u00E9stamo es de ' + anosOp + ' a\u00F1o' + (anosOp > 1 ? 's' : '') + ', contados desde la fecha de desembolso. El vencimiento efectivo se producir\u00E1 en el momento de la venta del inmueble objeto de la operaci\u00F3n.\n\nEn caso de que la venta no se produjera en el plazo estimado, la PRESTATARIA continuar\u00E1 con la explotaci\u00F3n del activo y la b\u00FAsqueda de comprador, sin que ello suponga incumplimiento del contrato.',
    },
    {
      titulo: 'QUINTA. \u2014 RETRIBUCI\u00D3N',
      texto: d.tipo === 'fijo'
        ? 'El Pr\u00E9stamo devengar\u00E1 una retribuci\u00F3n fija del ' + d.rentFija + '% anual sobre el capital prestado. Dicha retribuci\u00F3n se calcular\u00E1 desde la fecha de desembolso hasta la fecha de devoluci\u00F3n del principal.\n\nEl retorno total estimado por paquete, incluyendo la devoluci\u00F3n del principal y la retribuci\u00F3n acumulada, asciende a ' + fmtEur(d.retornoPorPaquete) + '.'
        : 'El Pr\u00E9stamo devengar\u00E1 una retribuci\u00F3n variable vinculada al beneficio neto obtenido en la venta del inmueble. El PRESTAMISTA participar\u00E1 proporcionalmente en el beneficio seg\u00FAn su aportaci\u00F3n respecto al capital total.\n\nEl retorno estimado por paquete, en el escenario realista, asciende a ' + fmtEur(d.retornoPorPaquete) + '.',
    },
  ];

  if (esAlquiler && reparteExplot) {
    clausulas.push({
      titulo: 'SEXTA. \u2014 DISTRIBUCI\u00D3N DE BENEFICIOS DE EXPLOTACI\u00D3N',
      texto: 'Durante el periodo de explotaci\u00F3n tur\u00EDstica del inmueble, la PRESTATARIA distribuir\u00E1 anualmente entre los prestamistas el beneficio neto de dicha explotaci\u00F3n, de forma proporcional a su aportaci\u00F3n.\n\nLa PRESTATARIA retendr\u00E1 un ' + (d.comisionPromotoraPct || 10) + '% del beneficio neto como comisi\u00F3n de gesti\u00F3n. El ' + (100 - (d.comisionPromotoraPct || 10)) + '% restante se repartir\u00E1 entre los prestamistas.\n\nDistribuci\u00F3n estimada anual por paquete: ' + fmtEur(d.cashflowPorPaqueteAnual) + '.\n\nLos importes percibidos por explotaci\u00F3n se descontar\u00E1n del retorno total a percibir en el momento de la venta.',
    });
  }

  const numSig = esAlquiler && reparteExplot ? 'S\u00C9PTIMA' : 'SEXTA';
  const numSig2 = esAlquiler && reparteExplot ? 'OCTAVA' : 'S\u00C9PTIMA';
  const numSig3 = esAlquiler && reparteExplot ? 'NOVENA' : 'OCTAVA';
  const numSig4 = esAlquiler && reparteExplot ? 'D\u00C9CIMA' : 'NOVENA';
  const numSig5 = esAlquiler && reparteExplot ? 'UND\u00C9CIMA' : 'D\u00C9CIMA';

  clausulas.push({
    titulo: numSig + '. \u2014 DEVOLUCI\u00D3N DEL PRINCIPAL',
    texto: 'La devoluci\u00F3n \u00EDntegra del principal del Pr\u00E9stamo se realizar\u00E1 en el momento de la venta del inmueble, una vez deducidos los gastos de la operaci\u00F3n, impuestos y, en su caso, los importes ya distribuidos por explotaci\u00F3n.\n\nLa PRESTATARIA abonar\u00E1 al PRESTAMISTA el capital prestado m\u00E1s la retribuci\u00F3n devengada, en un \u00FAnico pago, en un plazo m\u00E1ximo de 30 d\u00EDas naturales desde el cobro efectivo de la venta.',
  });

  clausulas.push({
    titulo: numSig2 + '. \u2014 GARANT\u00CDAS',
    texto: 'El Pr\u00E9stamo queda garantizado con el valor del inmueble objeto de la operaci\u00F3n, sito en ' + ubicacion + '.\n\nEl valor estimado de venta del activo reformado es de ' + fmtEur(kpis.precioVenta) + ', lo que representa una cobertura del ' + fmt(kpis.precioVenta / d.capitalTotal * 100) + '% sobre el capital total prestado.\n\nEn caso de impago, el PRESTAMISTA podr\u00E1 instar las acciones legales que correspondan, incluyendo la ejecuci\u00F3n sobre el activo inmobiliario.',
  });

  clausulas.push({
    titulo: numSig3 + '. \u2014 NO CANCELACI\u00D3N ANTICIPADA',
    texto: 'El PRESTAMISTA no podr\u00E1 exigir la devoluci\u00F3n anticipada del Pr\u00E9stamo antes de la venta del inmueble, salvo en caso de incumplimiento grave por parte de la PRESTATARIA de las obligaciones establecidas en el presente contrato.',
  });

  clausulas.push({
    titulo: numSig4 + '. \u2014 INFORMACI\u00D3N Y TRANSPARENCIA',
    texto: 'La PRESTATARIA se compromete a facilitar al PRESTAMISTA, con periodicidad trimestral, un informe del estado de la operaci\u00F3n, incluyendo:\n\na) Avance de las obras de reforma.\nb) Estado de la explotaci\u00F3n tur\u00EDstica y ocupaci\u00F3n (si aplica).\nc) Situaci\u00F3n del proceso de venta.\nd) Cualquier circunstancia relevante que afecte a la operaci\u00F3n.',
  });

  clausulas.push({
    titulo: numSig5 + '. \u2014 JURISDICCI\u00D3N',
    texto: 'Para cualquier controversia derivada del presente contrato, las partes se someten a los Juzgados y Tribunales de _________________________, con renuncia expresa a cualquier otro fuero que pudiera corresponderles.\n\nY en prueba de conformidad, firman el presente contrato por duplicado en _________________________, a _____ de _____________ de 20____.\n\n\n\nFdo.: EL PRESTAMISTA                                    Fdo.: LA PRESTATARIA',
  });

  // Renderizar cláusulas
  clausulas.forEach(cl => {
    elements.push(new Paragraph({
      spacing: { before: 250, after: 80 },
      children: [
        new TextRun({ text: cl.titulo, font: 'Calibri', size: 21, bold: true, color: COLORS.primary }),
      ],
    }));
    cl.texto.split('\n').forEach(linea => {
      if (linea.trim()) {
        elements.push(new Paragraph({
          spacing: { after: 60 },
          children: [
            new TextRun({ text: linea.trim(), font: 'Calibri', size: 20, color: COLORS.text }),
          ],
        }));
      } else {
        elements.push(new Paragraph({ spacing: { after: 40 } }));
      }
    });
  });

  return elements;
}

function crearEscenariosTemporales(et, datos) {
  if (!et || !et.resultados || et.resultados.length < 2) return [];
  const modalidad = datos.f_modalidad || 'hipoteca';
  const esInversores = modalidad.startsWith('inversores');

  const elements = [];
  elements.push(new Paragraph({ spacing: { before: 400 } }));
  elements.push(crearSubtitulo('Comparativa de escenarios temporales'));
  elements.push(crearParrafo('Rentabilidad estimada seg\u00FAn el momento de venta, incluyendo ingresos de explotaci\u00F3n si aplican.'));

  // Construir filas: [label, val1, val2, val3]
  const r = et.resultados;
  const filas = [
    ['Concepto', ...et.etiquetas],
    ['Beneficio explotaci\u00F3n', ...r.map(k => fmtEur(k.esAlquiler ? Math.round(k.ingresosAcumulados) : 0))],
    ['Beneficio neto total', ...r.map(k => fmtEur(Math.round(k.beneficioNeto)))],
    ['ROI total', ...r.map(k => fmt(k.ROIsobreInversion) + '%')],
    ['Rent. anualizada', ...r.map(k => fmt(k.rentabilidadAnualizada) + '%')],
  ];

  if (esInversores) {
    filas.push(['Retorno/paquete', ...r.map(k => k.distribucionInversores ? fmtEur(k.distribucionInversores.retornoPorPaquete) : '-')]);
    filas.push(['Rent. inversor', ...r.map(k => k.distribucionInversores ? fmt(k.distribucionInversores.rentTotalPct) + '%' : '-')]);
  }

  const numCols = et.etiquetas.length + 1;
  const colWidth = Math.floor(100 / numCols);

  const tabla = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    layout: TableLayoutType.FIXED,
    rows: filas.map((fila, i) => {
      const esHeader = i === 0;
      return new TableRow({
        tableHeader: esHeader,
        children: fila.map((celda, j) => {
          let bgColor = i % 2 === 0 ? COLORS.white : COLORS.lightGray;
          if (esHeader) bgColor = COLORS.secondary;
          return new TableCell({
            width: { size: j === 0 ? 30 : colWidth, type: WidthType.PERCENTAGE },
            shading: { type: ShadingType.SOLID, color: bgColor },
            verticalAlign: VerticalAlign.CENTER,
            margins: { top: 50, bottom: 50, left: 80, right: 80 },
            children: [
              new Paragraph({
                alignment: j === 0 ? AlignmentType.LEFT : AlignmentType.CENTER,
                children: [
                  new TextRun({ text: celda, font: 'Calibri', size: 17, bold: esHeader || j === 0, color: esHeader ? COLORS.white : COLORS.text }),
                ],
              }),
            ],
          });
        }),
      });
    }),
  });
  elements.push(tabla);

  return elements;
}

// ================================
// Función principal
// ================================
function crearSeccionDocumentacion(datos, fotos) {
  const elements = [];

  // Fotos
  const fotoEntries = Object.entries(fotos || {});
  if (fotoEntries.length > 0) {
    elements.push(crearSubtitulo('Documentaci\u00F3n Gr\u00E1fica'));
    fotoEntries.forEach(([key, foto]) => {
      try {
        elements.push(new Paragraph({
          spacing: { before: 200 },
          children: [
            new ImageRun({
              data: foto.buffer,
              transformation: { width: 500, height: 350 },
              type: 'jpg',
            }),
          ],
        }));
        elements.push(new Paragraph({
          spacing: { after: 200 },
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({ text: foto.label, font: 'Calibri', size: 18, italics: true, color: COLORS.textLight }),
          ],
        }));
      } catch (e) {
        elements.push(crearParrafo('[Imagen no disponible: ' + foto.label + ']'));
      }
    });
  }

  // Datos registrales
  const tieneRegistral = datos.j_num_finca || datos.j_titular || datos.j_tomo;
  if (tieneRegistral) {
    elements.push(new Paragraph({ spacing: { before: 300 } }));
    elements.push(crearSubtitulo('Situaci\u00F3n Registral'));

    const filasReg = [];
    if (datos.j_num_finca) filasReg.push(['N\u00BA de finca', datos.j_num_finca]);
    if (datos.j_tomo) filasReg.push(['Tomo', datos.j_tomo]);
    if (datos.j_libro) filasReg.push(['Libro', datos.j_libro]);
    if (datos.j_inscripcion) filasReg.push(['Inscripci\u00F3n', datos.j_inscripcion]);
    if (datos.j_titular) filasReg.push(['Titular registral', datos.j_titular]);
    if (datos.j_superficie_registral) filasReg.push(['Superficie registral', datos.j_superficie_registral + ' m\u00B2']);
    if (datos.a_ref_catastral) filasReg.push(['Referencia catastral', datos.a_ref_catastral]);

    const cargasLabel = datos.j_cargas === 'si' ? 'S\u00ED \u2014 ' + (datos.j_cargas_detalle || 'Ver nota simple') : datos.j_cargas === 'desconocido' ? 'Pendiente de verificar' : 'Libre de cargas';
    filasReg.push(['Cargas y grav\u00E1menes', cargasLabel]);

    elements.push(...crearTablaDesglose('', filasReg));

    if (datos.j_notas_registrales) {
      elements.push(new Paragraph({ spacing: { before: 100 } }));
      elements.push(crearParrafo(datos.j_notas_registrales));
    }

    // Alerta si hay cargas
    if (datos.j_cargas === 'si') {
      elements.push(new Paragraph({ spacing: { before: 100 } }));
      elements.push(crearCajaAlerta('ATENCI\u00D3N: El inmueble presenta cargas registrales. Es imprescindible verificar su cancelaci\u00F3n antes de la adquisici\u00F3n.', 'critico'));
    }
  }

  // Estado de suministros
  const suministros = [
    { nombre: 'Electricidad', estado: datos.j_elec_estado, cups: datos.j_elec_cups, extra: datos.j_elec_potencia ? datos.j_elec_potencia + ' kW' : '', coste: datos.j_elec_coste },
    { nombre: 'Agua', estado: datos.j_agua_estado, cups: datos.j_agua_contrato, extra: '', coste: datos.j_agua_coste },
    { nombre: 'Gas', estado: datos.j_gas_estado, cups: datos.j_gas_cups, extra: '', coste: datos.j_gas_coste },
    { nombre: 'Telecomunicaciones', estado: datos.j_telco_estado, cups: '', extra: datos.j_telco_tipo || '', coste: datos.j_telco_coste },
  ];

  const tieneSuministros = suministros.some(s => s.estado && s.estado !== 'pendiente');
  if (tieneSuministros) {
    elements.push(new Paragraph({ spacing: { before: 300 } }));
    elements.push(crearSubtitulo('Estado de Suministros'));

    const estadoLabels = {
      activo: 'Contratado y activo', baja: 'Dado de baja', sin_cups: 'Sin suministro (sin CUPS)',
      sin_acometida: 'Sin acometida', sin_contador: 'Sin contador', sin_suministro: 'Sin suministro',
      no_necesario: 'No necesario', disponible: 'Disponible (sin contratar)',
      solo_adsl: 'Solo ADSL', sin_cobertura: 'Sin cobertura', conectado: 'Conectado',
      pendiente_obra: 'Pendiente de obra', pendiente: 'Pendiente de documentar',
    };

    const filasSumin = suministros.map(s => {
      const estado = estadoLabels[s.estado] || s.estado || 'Pendiente';
      const detalle = [s.cups, s.extra].filter(Boolean).join(' \u2014 ');
      return [s.nombre, estado + (detalle ? ' (' + detalle + ')' : ''), s.coste ? fmtEur(s.coste) : '-'];
    });

    const totalCoste = suministros.reduce((sum, s) => sum + (parseFloat(s.coste) || 0), 0);
    filasSumin.push(['TOTAL GESTIONES SUMINISTROS', '', fmtEur(totalCoste)]);

    // Tabla 3 columnas
    const headerRow = new TableRow({
      tableHeader: true,
      children: ['Suministro', 'Estado', 'Coste gesti\u00F3n'].map((h, j) => new TableCell({
        width: { size: j === 0 ? 25 : j === 1 ? 50 : 25, type: WidthType.PERCENTAGE },
        shading: { type: ShadingType.SOLID, color: COLORS.secondary },
        margins: { top: 50, bottom: 50, left: 80, right: 80 },
        children: [new Paragraph({ alignment: j === 2 ? AlignmentType.RIGHT : AlignmentType.LEFT, children: [new TextRun({ text: h, font: 'Calibri', size: 18, bold: true, color: COLORS.white })] })],
      })),
    });

    const dataRows = filasSumin.map((fila, i) => {
      const esTotal = i === filasSumin.length - 1;
      const bg = esTotal ? COLORS.primary : (i % 2 === 0 ? COLORS.lightGray : COLORS.white);
      const tc = esTotal ? COLORS.white : COLORS.text;
      return new TableRow({
        children: fila.map((celda, j) => new TableCell({
          shading: { type: ShadingType.SOLID, color: bg },
          margins: { top: 50, bottom: 50, left: 80, right: 80 },
          children: [new Paragraph({ alignment: j === 2 ? AlignmentType.RIGHT : AlignmentType.LEFT, children: [new TextRun({ text: celda, font: 'Calibri', size: 17, bold: esTotal || j === 0, color: tc })] })],
        })),
      });
    });

    elements.push(new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      layout: TableLayoutType.FIXED,
      rows: [headerRow, ...dataRows],
    }));

    // Alertas por suministro problemático
    const problematicos = suministros.filter(s => ['sin_cups', 'sin_acometida', 'sin_contador', 'sin_suministro', 'sin_cobertura'].includes(s.estado));
    if (problematicos.length > 0) {
      elements.push(new Paragraph({ spacing: { before: 100 } }));
      elements.push(crearCajaAlerta(
        'ATENCI\u00D3N: ' + problematicos.map(s => s.nombre).join(', ') + ' requiere' + (problematicos.length > 1 ? 'n' : '') + ' alta nueva o acometida. Contemplar plazos de 2-12 semanas y costes adicionales en la planificaci\u00F3n.',
        'atencion'
      ));
    }
  }

  return elements;
}

async function generarDocx(datos, escenarios, textosIA, escenariosTemporales, fotos) {
  const kpis = escenarios.realista;

  const children = [
    // PORTADA
    ...crearPortada(datos, kpis),
    new Paragraph({ children: [new PageBreak()] }),

    // DOCUMENTACIÓN GRÁFICA Y REGISTRAL
    ...crearSeccionDocumentacion(datos, fotos),
    ...(Object.keys(fotos || {}).length > 0 || datos.j_num_finca || datos.j_titular ? [new Paragraph({ children: [new PageBreak()] })] : []),

    // SECCIÓN I: Resumen Ejecutivo
    ...crearTituloSeccion('I', 'Resumen Ejecutivo'),
    ...crearParrafosDesdeTexto(textosIA.resumenEjecutivo),

    // KPIs destacados
    new Paragraph({ spacing: { before: 300 } }),
    crearTarjetaKPI('Inversi\u00F3n Total', fmtEur(kpis.inversionTotal)),
    new Paragraph({ spacing: { before: 150 } }),

    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      layout: TableLayoutType.FIXED,
      rows: [
        new TableRow({
          children: [
            { label: 'ROI', valor: fmtPct(kpis.ROIsobreInversion) },
            { label: 'Yield Neto', valor: fmtPct(kpis.yieldNeto) },
            { label: 'Cashflow/mes', valor: fmtEur(kpis.cashflowNetoMensual) },
            { label: 'Benef. Neto', valor: fmtEur(kpis.beneficioNeto) },
          ].map(({ label, valor }) =>
            new TableCell({
              width: { size: 25, type: WidthType.PERCENTAGE },
              shading: { type: ShadingType.SOLID, color: COLORS.secondary },
              verticalAlign: VerticalAlign.CENTER,
              margins: { top: 120, bottom: 120, left: 80, right: 80 },
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  spacing: { after: 30 },
                  children: [new TextRun({ text: label.toUpperCase(), font: 'Calibri', size: 16, color: COLORS.mediumGray, bold: true })],
                }),
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [new TextRun({ text: valor, font: 'Calibri', size: 26, bold: true, color: COLORS.white })],
                }),
              ],
            })
          ),
        }),
      ],
    }),

    new Paragraph({ children: [new PageBreak()] }),

    // SECCIÓN II: Escenarios
    ...crearTituloSeccion('II', 'An\u00E1lisis de Escenarios'),
    crearParrafo('A continuaci\u00F3n se presentan tres escenarios de inversi\u00F3n con diferentes hip\u00F3tesis de mercado:'),
    new Paragraph({ spacing: { before: 100 } }),

    // Tabla de ajustes de escenarios
    crearCajaAlerta('Pesimista: precio venta -15%, ocupaci\u00F3n -20pp, reforma +15%. Realista: datos del formulario. Optimista: venta +10%, ocupaci\u00F3n +15pp, reforma sin imprevistos.', 'atencion'),
    new Paragraph({ spacing: { before: 200 } }),

    crearTablaEscenarios(escenarios),

    new Paragraph({ spacing: { before: 300 } }),

    // Desglose de inversión
    ...crearTablaDesglose('Desglose de la Inversi\u00F3n (Escenario Realista)', [
      ['Precio de compra', fmtEur(kpis.precioCompra)],
      ['Gastos de adquisici\u00F3n (ITP + notaria + registro + gestor\u00EDa)', fmtEur(kpis.gastosCompra)],
      ['Coste total de compra', fmtEur(kpis.costeTotalCompra), true],
      ['Reforma (incl. imprevistos)', fmtEur(kpis.costeTotalReforma - (datos.c_mobiliario || 0) - (datos.c_honorarios_profesionales || 0) - (datos.c_licencias || 0))],
      ['Mobiliario y equipamiento', fmtEur(datos.c_mobiliario || 0)],
      ['Honorarios profesionales', fmtEur(datos.c_honorarios_profesionales || 0)],
      ['Licencias y permisos', fmtEur(datos.c_licencias || 0)],
      ['Coste total reforma', fmtEur(kpis.costeTotalReforma), true],
      ['INVERSI\u00D3N TOTAL', fmtEur(kpis.inversionTotal), true],
    ]),

    new Paragraph({ spacing: { before: 200 } }),

    // Desglose de gastos operativos
    ...crearTablaDesglose('Gastos Operativos Anuales', [
      ['Comunidad de propietarios', fmtEur((datos.d_comunidad || 0) * 12)],
      ['IBI', fmtEur(datos.d_ibi || 0)],
      ['Seguro', fmtEur(datos.d_seguro || 0)],
      ['Suministros', fmtEur((datos.d_suministros || 0) * 12)],
      ['Limpieza (' + kpis.estanciasAnuales + ' estancias)', fmtEur(kpis.estanciasAnuales * (datos.d_limpieza || 0))],
      ['Mantenimiento', fmtEur(datos.d_mantenimiento || 0)],
      ['Gesti\u00F3n profesional', fmtEur((datos.d_gestion || 0) * 12)],
      ['Comisi\u00F3n plataformas', fmtEur(kpis.ingresoBrutoAnual * ((datos.d_comision_plataforma || 15) / 100))],
      ['TOTAL GASTOS OPERATIVOS', fmtEur(kpis.gastosOperativosAnual), true],
    ]),

    new Paragraph({ children: [new PageBreak()] }),

    // SECCIÓN III: Análisis del activo y mercado
    ...crearTituloSeccion('III', 'An\u00E1lisis del Activo y Mercado'),
    crearSubtitulo('An\u00E1lisis del Activo'),
    ...crearParrafosDesdeTexto(textosIA.analisisActivo),
    crearSubtitulo('An\u00E1lisis de Mercado'),
    ...crearParrafosDesdeTexto(textosIA.analisisMercado),

    new Paragraph({ children: [new PageBreak()] }),

    // SECCIÓN IV: Riesgos
    ...crearTituloSeccion('IV', 'An\u00E1lisis de Riesgos'),
    ...crearTablaRiesgos(textosIA.analisisRiesgos),

    // Alerta según ROI
    new Paragraph({ spacing: { before: 300 } }),
    crearCajaAlerta(
      kpis.ROIsobreInversion > 15
        ? `ROI del ${fmtPct(kpis.ROIsobreInversion)} — La operaci\u00F3n presenta una rentabilidad atractiva con margen de seguridad razonable.`
        : kpis.ROIsobreInversion > 5
        ? `ROI del ${fmtPct(kpis.ROIsobreInversion)} — Rentabilidad moderada. Conviene analizar posibilidades de optimizaci\u00F3n.`
        : `ROI del ${fmtPct(kpis.ROIsobreInversion)} — Rentabilidad ajustada. Se recomienda precauci\u00F3n y revisiar hip\u00F3tesis.`,
      kpis.ROIsobreInversion > 15 ? 'ok' : kpis.ROIsobreInversion > 5 ? 'atencion' : 'critico'
    ),

    new Paragraph({ children: [new PageBreak()] }),

    // SECCIÓN V: Conclusión
    ...crearTituloSeccion('V', 'Conclusi\u00F3n y Pr\u00F3ximos Pasos'),
    ...crearParrafosDesdeTexto(textosIA.conclusion),

    // Resultado final
    new Paragraph({ spacing: { before: 300 } }),
    ...crearTablaDesglose('Resultado Final de la Operaci\u00F3n', [
      ['Precio de venta real', fmtEur(kpis.precioVenta)],
      ...(kpis.precioEscrituraVenta && kpis.precioEscrituraVenta !== kpis.precioVenta ? [['Precio escrituraci\u00F3n venta', fmtEur(kpis.precioEscrituraVenta)]] : []),
      ['(-) Inversi\u00F3n total', fmtEur(kpis.inversionTotal)],
      ['(+) Ingresos explotaci\u00F3n (' + kpis.anosOperacion + ' a\u00F1os)', fmtEur(kpis.ingresosAcumulados)],
      ['Beneficio bruto', fmtEur(kpis.beneficioBruto), true],
      ['(-) Impuestos totales', fmtEur(kpis.totalImpuestos)],
      ['(-) Gastos de venta', fmtEur(kpis.gastosVenta)],
      ...(kpis.feeGestionTotal > 0 ? [['(-) Fee gesti\u00F3n promotor', fmtEur(kpis.feeGestionTotal)]] : []),
      ['BENEFICIO NETO', fmtEur(kpis.beneficioNeto), true],
    ]),

    new Paragraph({ spacing: { before: 400 } }),
    crearTarjetaKPI('Multiplicador de Capital', fmt(kpis.multiplicadorCapital) + 'x'),

    new Paragraph({ children: [new PageBreak()] }),

    // SECCIÓN VI: Programa de pagos
    ...crearTituloSeccion('VI', 'Programa de Beneficios y Distribuci\u00F3n'),
    ...crearProgramaPagos(datos, kpis),
    ...crearEscenariosTemporales(escenariosTemporales, datos),

    // SECCIÓN VII: Proceso de inversión (solo si hay inversores)
    ...(kpis.distribucionInversores ? [new Paragraph({ children: [new PageBreak()] })] : []),
    ...crearProcesoInversion(datos, kpis),

    // CONTRATO MODELO (solo si hay inversores)
    ...crearContratoInversor(datos, kpis),

    // Disclaimer
    new Paragraph({ spacing: { before: 600 } }),
    new Paragraph({
      spacing: { after: 100 },
      children: [
        new TextRun({
          text: 'Disclaimer: Este informe tiene car\u00E1cter meramente informativo y no constituye asesoramiento financiero, fiscal ni legal. Las proyecciones se basan en hip\u00F3tesis y datos proporcionados por el usuario, que pueden no reflejar la realidad futura del mercado. Se recomienda contrastar con profesionales cualificados antes de tomar decisiones de inversi\u00F3n.',
          font: 'Calibri', size: 16, italics: true, color: COLORS.textLight,
        }),
      ],
    }),
  ];

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: { font: 'Calibri', size: 21, color: COLORS.text },
        },
      },
    },
    sections: [{
      properties: {
        page: {
          margin: { top: 1000, bottom: 1000, left: 1200, right: 1200 },
        },
      },
      children,
    }],
  });

  return Packer.toBuffer(doc);
}

module.exports = { generarDocx };
