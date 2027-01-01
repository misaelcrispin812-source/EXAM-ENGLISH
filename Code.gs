function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('No se recibieron datos del formulario.');
    }

    const datos = JSON.parse(e.postData.contents);
    const tipo = String(datos.tipo || '');
    const rutas = [
      { prefijo: 'A1', pestana: 'NOTAS A1', aprobadoDesde: 130 },
      { prefijo: 'A2 Key', pestana: 'NOTAS A2', aprobadoDesde: 120 },
      { prefijo: 'B1 Preliminary', pestana: 'NOTAS B1', aprobadoDesde: 140 },
      { prefijo: 'B2 First', pestana: 'NOTAS B2', aprobadoDesde: 160 },
      { prefijo: 'C1 Advanced', pestana: 'NOTAS C1', aprobadoDesde: 160 },
      { prefijo: 'C2 Proficiency', pestana: 'NOTAS C2', aprobadoDesde: 160 }
    ];
    const ruta = rutas.find(item => tipo.startsWith(item.prefijo));
    if (!ruta) throw new Error('No se reconoce el nivel del simulador: ' + tipo);

    const hoja = SpreadsheetApp
      .openById('1afafERch5cC-bMpJ1okzuKwyFT5kt3HhvCyx0JoulPw')
      .getSheetByName(ruta.pestana);
    if (!hoja) throw new Error('No existe la pestaña "' + ruta.pestana + '".');

    const textoSeguro = valor => {
      const texto = String(valor ?? '').trim();
      return /^[=+\-@]/.test(texto) ? "'" + texto : texto;
    };

    const validarPorcentaje = (valor, nombre, maximo = 100) => {
      if (valor === '' || valor == null) return '';
      const numero = Number(valor);
      if (!Number.isFinite(numero) || numero < 0 || numero > maximo) {
        throw new Error(nombre + ' debe estar entre 0 y ' + maximo + '.');
      }
      return numero;
    };

    const nombre = textoSeguro(datos.estudiante);
    const intentoId = textoSeguro(datos.intentoId);
    if (!nombre) throw new Error('Falta el nombre del estudiante.');
    if (!intentoId) throw new Error('Falta el ID del intento.');

    const examenCompleto = datos.examenCompleto === true;
    if (examenCompleto && typeof datos.aprobado !== 'boolean') {
      throw new Error('El estado de aprobación del examen completo no es válido.');
    }

    const nota20 = examenCompleto
      ? validarPorcentaje(datos.nota20, 'La nota sobre 20', 20)
      : '';
    if (examenCompleto && nota20 === '') {
      throw new Error('Falta la nota sobre 20 del examen completo.');
    }

    const porcentaje = validarPorcentaje(datos.porcentaje, 'El porcentaje');
    const destrezas = datos.destrezas || {};
    const identificador = textoSeguro(
      datos.identificador || datos.correo || nombre
    ).toLowerCase();

    const encabezados = [
      'Fecha', 'Estudiante', 'Correo', 'Nivel y tipo', 'Nota', 'Puntaje',
      'Porcentaje', 'ID intento', 'Estado', 'Avance', 'Reading %',
      'Writing %', 'Listening %', 'Speaking %', 'Grammar %', 'Aprobado',
      'Nota /20', 'Identificador'
    ];
    hoja.getRange(1, 1, 1, encabezados.length).setValues([encabezados]);

    const fila = [
      new Date(),
      nombre,
      textoSeguro(datos.correo),
      textoSeguro(tipo),
      textoSeguro(datos.nota),
      textoSeguro(datos.puntaje),
      porcentaje,
      intentoId,
      textoSeguro(datos.estado),
      textoSeguro(datos.avance),
      validarPorcentaje(destrezas.reading, 'Reading'),
      validarPorcentaje(destrezas.writing, 'Writing'),
      validarPorcentaje(destrezas.listening, 'Listening'),
      validarPorcentaje(destrezas.speaking, 'Speaking'),
      validarPorcentaje(destrezas.grammar, 'Grammar'),
      examenCompleto ? datos.aprobado : '',
      nota20,
      identificador
    ];

    const ultimaFilaUsada = Math.max(hoja.getLastRow(), 2);
    const ids = hoja
      .getRange(2, 8, ultimaFilaUsada - 1, 1)
      .getDisplayValues();
    let filaExistente = 0;
    let ultimaFilaDatos = 1;

    ids.forEach((celda, indice) => {
      const id = celda[0].trim();
      if (!id) return;
      ultimaFilaDatos = indice + 2;
      if (id === intentoId) filaExistente = indice + 2;
    });

    const filaDestino = filaExistente || ultimaFilaDatos + 1;
    hoja.getRange(filaDestino, 1, 1, fila.length).setValues([fila]);
    actualizarResumenDeNotas(hoja, ruta, encabezados);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function recalcularResumenNotas() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const rutas = [
      { prefijo: 'A1', pestana: 'NOTAS A1', aprobadoDesde: 130 },
      { prefijo: 'A2 Key', pestana: 'NOTAS A2', aprobadoDesde: 120 },
      { prefijo: 'B1 Preliminary', pestana: 'NOTAS B1', aprobadoDesde: 140 },
      { prefijo: 'B2 First', pestana: 'NOTAS B2', aprobadoDesde: 160 },
      { prefijo: 'C1 Advanced', pestana: 'NOTAS C1', aprobadoDesde: 160 },
      { prefijo: 'C2 Proficiency', pestana: 'NOTAS C2', aprobadoDesde: 160 }
    ];
    const encabezados = [
      'Fecha', 'Estudiante', 'Correo', 'Nivel y tipo', 'Nota', 'Puntaje',
      'Porcentaje', 'ID intento', 'Estado', 'Avance', 'Reading %',
      'Writing %', 'Listening %', 'Speaking %', 'Grammar %', 'Aprobado',
      'Nota /20', 'Identificador'
    ];
    const libro = SpreadsheetApp.openById(
      '1afafERch5cC-bMpJ1okzuKwyFT5kt3HhvCyx0JoulPw'
    );
    rutas.forEach(ruta => {
      const hoja = libro.getSheetByName(ruta.pestana);
      if (!hoja) throw new Error('No existe la pestaña "' + ruta.pestana + '".');
      hoja.getRange(1, 1, 1, encabezados.length).setValues([encabezados]);
      actualizarResumenDeNotas(hoja, ruta, encabezados);
    });
  } finally {
    lock.releaseLock();
  }
}

function actualizarResumenDeNotas(hoja, ruta, encabezados) {
  const ultimaFilaUsada = Math.max(hoja.getLastRow(), 2);
  const ids = hoja
    .getRange(2, 8, ultimaFilaUsada - 1, 1)
    .getDisplayValues();
  let ultimaFilaDatos = 1;
  ids.forEach((celda, indice) => {
    if (celda[0].trim()) ultimaFilaDatos = indice + 2;
  });

  const filasDatos = ultimaFilaDatos > 1
    ? hoja.getRange(2, 1, ultimaFilaDatos - 1, encabezados.length).getValues()
    : [];
  const registros = filasDatos.filter(registro =>
    String(registro[7] || '').trim()
  );
  const comoNumero = valor =>
    valor !== '' && valor != null && Number.isFinite(Number(valor))
      ? Number(valor)
      : null;
  const promedio = valores => {
    const numeros = valores.map(comoNumero).filter(valor => valor !== null);
    return numeros.length
      ? numeros.reduce((suma, valor) => suma + valor, 0) / numeros.length
      : '';
  };
  const completoDeDatos = registro =>
    registro[15] === true ||
    registro[15] === false ||
    (
      /examen\s+completo/i.test(String(registro[3] || '')) &&
      /^completo$/i.test(String(registro[8] || '').trim())
    );
  const puntajeDeEscala = registro => {
    const puntaje = String(registro[5] || '').replace(',', '.');
    const coincidencia = puntaje.match(/^\s*(\d+(?:\.\d+)?)/);
    return coincidencia ? Number(coincidencia[1]) : null;
  };
  const porcentajeDeDetalle = (detalle, destreza) => {
    const expresion = new RegExp(
      '(?:^|;)\\s*' + destreza + '[^:]*:[^;]*?(\\d+(?:[.,]\\d+)?)\\s*%',
      'i'
    );
    const coincidencia = String(detalle || '').match(expresion);
    return coincidencia ? Number(coincidencia[1].replace(',', '.')) : '';
  };

  registros.forEach(registro => {
    if (completoDeDatos(registro)) {
      const escala = puntajeDeEscala(registro);
      if (typeof registro[15] !== 'boolean' && escala !== null) {
        registro[15] = escala >= ruta.aprobadoDesde;
      }

      if (comoNumero(registro[16]) === null) {
        const porcentajeGeneral = comoNumero(registro[6]);
        if (porcentajeGeneral !== null) {
          registro[16] = Number((porcentajeGeneral / 5).toFixed(2));
        }
      }

      [
        ['Reading', 10],
        ['Writing', 11],
        ['Listening', 12],
        ['Speaking', 13],
        ['Grammar(?:\\s+Lab)?', 14]
      ].forEach(([destreza, indice]) => {
        if (comoNumero(registro[indice]) === null) {
          const porcentajeDestreza = porcentajeDeDetalle(registro[9], destreza);
          if (porcentajeDestreza !== '') registro[indice] = porcentajeDestreza;
        }
      });
    }

    const idAlumno = String(registro[2] || registro[1] || '')
      .trim()
      .toLowerCase();
    if (idAlumno) registro[17] = idAlumno;
  });

  if (filasDatos.length) {
    hoja.getRange(2, 11, filasDatos.length, 8)
      .setValues(filasDatos.map(registro => registro.slice(10, 18)));
  }

  const completos = registros.filter(completoDeDatos);
  const aprobables = completos.filter(registro =>
    typeof registro[15] === 'boolean'
  );
  const notasCompletas = completos
    .map(registro => comoNumero(registro[16]))
    .filter(valor => valor !== null);
  const aprobados = aprobables.filter(registro => registro[15] === true).length;
  const alumnos = new Set(
    registros.map(registro => String(registro[17] || '').trim()).filter(Boolean)
  ).size;
  const promediosDestrezas = [10, 11, 12, 13, 14].map(indice =>
    promedio(completos.map(registro => registro[indice]))
  );
  const maximo = notasCompletas.length
    ? notasCompletas.reduce((mayor, nota) => Math.max(mayor, nota), -Infinity)
    : '';
  const tasaAprobacion = aprobables.length ? aprobados / aprobables.length : '';
  const resumen = [
    ['ESTADÍSTICAS · ' + ruta.prefijo, ''],
    ['Registros (incluye avances y prácticas)', registros.length],
    ['Exámenes completos', completos.length],
    ['Promedio de exámenes completos (/20)', promedio(notasCompletas)],
    ['Nota más alta (/20)', maximo],
    ['Aprobados en exámenes completos', aprobados],
    ['Exámenes completos con aprobación evaluable', aprobables.length],
    ['Tasa de aprobación (entre evaluables)', tasaAprobacion],
    ['Estudiantes identificados', alumnos],
    ['Destreza', 'Promedio en exámenes completos (%)'],
    ['Reading', promediosDestrezas[0]],
    ['Writing', promediosDestrezas[1]],
    ['Listening', promediosDestrezas[2]],
    ['Speaking', promediosDestrezas[3]],
    ['Grammar Lab', promediosDestrezas[4]]
  ];

  const identificadorPorIntento = new Map(
    registros.map(registro => [String(registro[7]), registro[17]])
  );
  hoja.getRange('R1:S30').clearContent();
  hoja.getRange(1, 1, 1, encabezados.length).setValues([encabezados]);
  if (ultimaFilaDatos > 1) {
    const filasTabla = hoja.getRange(2, 1, ultimaFilaDatos - 1, 8).getValues();
    const identificadores = filasTabla.map(registro => {
      const idIntento = String(registro[7] || '');
      return [idIntento ? identificadorPorIntento.get(idIntento) || '' : ''];
    });
    hoja.getRange(2, 18, identificadores.length, 1).setValues(identificadores);
  }
  hoja.getRange(1, 20, resumen.length, 2).setValues(resumen);

  hoja.getRange(1, 1, 1, encabezados.length)
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#185abc')
    .setWrap(true);
  hoja.setFrozenRows(1);
  hoja.setRowHeight(1, 38);
  hoja.getRange('T1:U1')
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#185abc');
  hoja.getRange('T10:U10').setFontWeight('bold').setBackground('#d9e8fb');

  if (ultimaFilaDatos > 1) {
    hoja.getRange('G2:G' + ultimaFilaDatos).setNumberFormat('0.0"%"');
    hoja.getRange('K2:O' + ultimaFilaDatos).setNumberFormat('0.0"%"');
    hoja.getRange('Q2:Q' + ultimaFilaDatos).setNumberFormat('0.00');
    hoja.getRange(2, 1, ultimaFilaDatos - 1, 1)
      .setNumberFormat('yyyy-mm-dd hh:mm');
  }
  hoja.getRange('U4:U5').setNumberFormat('0.00');
  hoja.getRange('U8').setNumberFormat('0.0%');
  hoja.getRange('U11:U15').setNumberFormat('0.0"%"');

  const rangoTabla = hoja.getRange(1, 1, Math.max(ultimaFilaDatos, 1), encabezados.length);
  const filtro = hoja.getFilter();
  if (filtro) {
    filtro.setRange(rangoTabla);
  } else {
    rangoTabla.createFilter();
  }

  [150, 180, 220, 210, 170, 120, 110, 210, 160, 360].forEach((ancho, indice) =>
    hoja.setColumnWidth(indice + 1, ancho)
  );
  [11, 12, 13, 14, 15].forEach(columna => hoja.setColumnWidth(columna, 105));
  hoja.setColumnWidth(16, 105);
  hoja.setColumnWidth(17, 100);
  hoja.setColumnWidth(18, 240);
  hoja.setColumnWidth(20, 270);
  hoja.setColumnWidth(21, 180);

  const tituloGrafico = 'Promedio por destreza · ' + ruta.prefijo;
  hoja.getCharts().forEach(grafico => {
    if (grafico.getOptions().get('title') === tituloGrafico) {
      hoja.removeChart(grafico);
    }
  });
  const grafico = hoja.newChart()
    .setChartType(Charts.ChartType.BAR)
    .addRange(hoja.getRange('T10:U15'))
    .setPosition(1, 23, 0, 0)
    .setOption('title', tituloGrafico)
    .setOption('legend', { position: 'none' })
    .build();
  hoja.insertChart(grafico);
}
