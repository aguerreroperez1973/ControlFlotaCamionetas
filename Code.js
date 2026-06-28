// ============================================================
//  CONTROL DE VEHÍCULOS — Code.gs  v3.3
//  Columna Empresa en Vehiculos y Conductores.
//  Vehículos Guiñez solo pueden ser conducidos por personal Guiñez.
// ============================================================

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Control de Vehículos')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

// ── Helpers ───────────────────────────────────────────────────
function ss()  { return SpreadsheetApp.getActiveSpreadsheet(); }

// Vehiculos:   Patente | Estado | Conductor | Inicio | Fin | Minutos | Empresa
// Conductores: Nombre  | Empresa
// Historial:   Patente | Conductor | Empresa Conductor | Empresa Vehiculo | Inicio | Fin | Minutos
function shV() { return getOrCreate('Vehiculos',   ['Patente','Estado','Conductor','Inicio','Fin','Minutos','Empresa']); }
function shC() { return getOrCreate('Conductores', ['Nombre','Empresa','Estado']); }
function shH() { return getOrCreate('Historial',   ['Patente','Conductor','Empresa Conductor','Empresa Vehiculo','Inicio','Fin','Minutos']); }

function getOrCreate(name, headers) {
  let sh = ss().getSheetByName(name);
  if (!sh) {
    sh = ss().insertSheet(name);
    sh.appendRow(headers);
    sh.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#1a1a1a').setFontColor('white');
    sh.setFrozenRows(1);
  }
  return sh;
}

function fmt(date) {
  if (!date) return '';
  try { return Utilities.formatDate(new Date(date), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm'); }
  catch(e) { return ''; }
}

// ── getAll ────────────────────────────────────────────────────
// Vehiculos col index: 0=Patente 1=Estado 2=Conductor 3=Inicio 4=Fin 5=Minutos 6=Empresa
// Conductores col index: 0=Nombre 1=Empresa
function getAll() {
  const vRows = shV().getDataRange().getValues().slice(1);
  const vehiculos = vRows.filter(r => r[0]).map(r => ({
    patente:   String(r[0]),
    estado:    String(r[1]),
    conductor: String(r[2] || ''),
    inicio:    r[3] ? fmt(r[3]) : '',
    fin:       r[4] ? fmt(r[4]) : '',
    minutos:   r[5] || 0,
    empresa:   String(r[6] || '')
  }));

  const cRows = shC().getDataRange().getValues().slice(1);
  const conductores = cRows.filter(r => r[0] && String(r[2] || 'Activo').trim() !== 'Inactivo').map(r => ({
    nombre:  String(r[0]),
    empresa: String(r[1] || ''),
    estado:  String(r[2] || 'Activo')
  }));

  return { vehiculos: vehiculos, conductores: conductores };
}

// ── iniciarViaje ──────────────────────────────────────────────
function iniciarViaje(patente, conductor) {
  const shVeh = shV();
  const shCon = shC();
  const dataV = shVeh.getDataRange().getValues();
  const dataC = shCon.getDataRange().getValues();

  // Obtener empresa del conductor
  const filaConductor = dataC.slice(1).find(r => String(r[0]) === conductor);
  if (!filaConductor) return { error: 'Conductor no encontrado: ' + conductor };
  const empresaConductor = String(filaConductor[1] || '').trim();

  // Validar: conductor ya tiene vehículo en uso
  for (let i = 1; i < dataV.length; i++) {
    if (String(dataV[i][1]) === 'En uso' && String(dataV[i][2]) === conductor) {
      return { error: conductor + ' ya tiene el vehículo ' + dataV[i][0] + ' en uso' };
    }
  }

  // Buscar vehículo y validar empresa
  for (let i = 1; i < dataV.length; i++) {
    if (String(dataV[i][0]) === patente) {
      if (String(dataV[i][1]) === 'En uso') {
        return { error: 'El vehículo ' + patente + ' ya está en uso por ' + dataV[i][2] };
      }

      const empresaVehiculo = String(dataV[i][6] || '').trim();

      // Solo restringir si el vehículo es Guiñez — otros vehículos los puede conducir cualquiera
      const esVehiculoGuinez = empresaVehiculo.toLowerCase() === 'guiñez';
      if (esVehiculoGuinez && empresaConductor.toLowerCase() !== 'guiñez') {
        return {
          error: 'El vehículo ' + patente + ' es de Guiñez y solo puede ser conducido por personal Guiñez. ' +
                 conductor + ' pertenece a ' + (empresaConductor || 'sin empresa asignada') + '.'
        };
      }

      shVeh.getRange(i+1,2).setValue('En uso');
      shVeh.getRange(i+1,3).setValue(conductor);
      shVeh.getRange(i+1,4).setValue(new Date());
      shVeh.getRange(i+1,5).setValue('');
      shVeh.getRange(i+1,6).setValue('');
      return { ok: true, empresaVehiculo: empresaVehiculo, empresaConductor: empresaConductor };
    }
  }
  return { error: 'Vehículo no encontrado: ' + patente };
}

// ── terminarViaje ─────────────────────────────────────────────
function terminarViaje(patente) {
  const shVeh = shV();
  const shCon = shC();
  const dataV = shVeh.getDataRange().getValues();
  const dataC = shCon.getDataRange().getValues();

  for (let i = 1; i < dataV.length; i++) {
    if (String(dataV[i][0]) === patente) {
      const inicio         = new Date(dataV[i][3]);
      const fin            = new Date();
      const minutos        = Math.round((fin - inicio) / 60000);
      const conductorNombre = String(dataV[i][2]);
      const empresaVehiculo = String(dataV[i][6] || '');

      // Obtener empresa del conductor para el historial
      const filaConductor = dataC.slice(1).find(r => String(r[0]) === conductorNombre);
      const empresaConductor = filaConductor ? String(filaConductor[1] || '') : '';

      shVeh.getRange(i+1,2).setValue('Disponible');
      shVeh.getRange(i+1,3).setValue('');
      shVeh.getRange(i+1,4).setValue('');
      shVeh.getRange(i+1,5).setValue(fin);
      shVeh.getRange(i+1,6).setValue(minutos);

      shH().appendRow([patente, conductorNombre, empresaConductor, empresaVehiculo, fmt(inicio), fmt(fin), minutos]);

      return { ok: true, minutos: minutos, conductor: conductorNombre };
    }
  }
  return { error: 'Vehículo no encontrado: ' + patente };
}

// ── Historial ─────────────────────────────────────────────────
function getHistorial(patente) {
  const rows = shH().getDataRange().getValues().slice(1);
  return {
    historial: rows.filter(r => String(r[0]) === patente)
      .map(r => ({ conductor: String(r[1]), empConductor: String(r[2]), empVehiculo: String(r[3]), inicio: String(r[4]), fin: String(r[5]), minutos: r[6] }))
      .reverse()
  };
}

function getHistorialAll() {
  const rows = shH().getDataRange().getValues().slice(1);
  return {
    historial: rows.filter(r => r[0])
      .map(r => ({ patente: String(r[0]), conductor: String(r[1]), empConductor: String(r[2]), empVehiculo: String(r[3]), inicio: String(r[4]), fin: String(r[5]), minutos: r[6] }))
      .reverse()
  };
}

// ── Vehículos CRUD ────────────────────────────────────────────
function agregarVehiculo(patenteEmpresa) {
  // Recibe "patente|empresa" como un solo string
  const partes = String(patenteEmpresa).split('|');
  const patente  = partes[0].trim().toUpperCase();
  const empresa  = partes.length > 1 ? partes[1].trim() : '';
  const sh = shV();
  const data = sh.getDataRange().getValues();
  if (data.some(r => String(r[0]) === patente)) return { error: 'Ya existe' };
  sh.appendRow([patente, 'Disponible', '', '', '', '', empresa]);
  return { ok: true };
}

function eliminarVehiculo(patente) {
  const sh = shV();
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === patente) { sh.deleteRow(i+1); return { ok: true }; }
  }
  return { error: 'No encontrado' };
}

// ── Conductores CRUD ──────────────────────────────────────────
function agregarConductor(nombreEmpresa) {
  // Recibe "nombre|empresa" como un solo string para evitar problemas con google.script.run
  const partes = String(nombreEmpresa).split('|');
  const nombre  = partes[0].trim();
  const empresa = partes.length > 1 ? partes[1].trim() : '';
  const sh = shC();
  const data = sh.getDataRange().getValues();
  if (data.some(r => String(r[0]).toLowerCase() === nombre.toLowerCase())) return { error: 'Ya existe' };
  sh.appendRow([nombre, empresa, 'Activo']);
  return { ok: true };
}

// Retorna TODOS los conductores (activos e inactivos) — solo para panel admin
function getAllConductores() {
  const cRows = shC().getDataRange().getValues().slice(1);
  const conductores = cRows.filter(r => r[0]).map(r => ({
    nombre:  String(r[0]),
    empresa: String(r[1] || ''),
    estado:  String(r[2] || 'Activo')
  }));
  return { conductores: conductores };
}

function eliminarConductor(nombre) {
  const sh = shC();
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === nombre) { sh.deleteRow(i+1); return { ok: true }; }
  }
  return { error: 'No encontrado' };
}

// ── Lista de empresas disponibles ─────────────────────────────
function getEmpresas() {
  const vRows = shV().getDataRange().getValues().slice(1);
  const cRows = shC().getDataRange().getValues().slice(1);
  const todas = [
    ...vRows.map(r => String(r[6] || '')),
    ...cRows.map(r => String(r[1] || ''))
  ].filter(Boolean);
  return { empresas: [...new Set(todas)].sort() };
}

// ── Migración: agrega columna Empresa si no existe ───────────
// Se llama automáticamente al iniciar la app
function migrarHojas() {
  const ss_ = ss();

  // Vehiculos: debe tener 7 columnas (col 7 = Empresa)
  const shv = ss_.getSheetByName('Vehiculos');
  if (shv) {
    const headersV = shv.getRange(1, 1, 1, shv.getLastColumn()).getValues()[0];
    if (!headersV.includes('Empresa')) {
      shv.getRange(1, headersV.length + 1).setValue('Empresa');
      shv.getRange(1, headersV.length + 1)
        .setFontWeight('bold').setBackground('#1a1a1a').setFontColor('white');
    }
  }

  // Conductores: debe tener 3 columnas (Nombre | Empresa | Estado)
  const shc = ss_.getSheetByName('Conductores');
  if (shc) {
    const headersC = shc.getRange(1, 1, 1, shc.getLastColumn()).getValues()[0];
    if (!headersC.includes('Empresa')) {
      const col = headersC.length + 1;
      shc.getRange(1, col).setValue('Empresa');
      shc.getRange(1, col).setFontWeight('bold').setBackground('#1a1a1a').setFontColor('white');
    }
    // Refetch after possible add
    const headersC2 = shc.getRange(1, 1, 1, shc.getLastColumn()).getValues()[0];
    if (!headersC2.includes('Estado')) {
      const col2 = headersC2.length + 1;
      shc.getRange(1, col2).setValue('Estado');
      shc.getRange(1, col2).setFontWeight('bold').setBackground('#1a1a1a').setFontColor('white');
      // Marcar conductores existentes como Activo si Estado está vacío
      const lastRow = shc.getLastRow();
      if (lastRow > 1) {
        for (let i = 2; i <= lastRow; i++) {
          const estadoCell = shc.getRange(i, col2);
          if (!estadoCell.getValue()) estadoCell.setValue('Activo');
        }
      }
    }
  }

  // Historial: verificar que tenga las columnas nuevas
  const shh = ss_.getSheetByName('Historial');
  if (shh) {
    const headersH = shh.getRange(1, 1, 1, shh.getLastColumn()).getValues()[0];
    if (!headersH.includes('Empresa Conductor')) {
      // Reconstruir cabecera completa
      const newHeaders = ['Patente','Conductor','Empresa Conductor','Empresa Vehiculo','Inicio','Fin','Minutos'];
      // Solo actualizar si tiene menos columnas que las esperadas
      if (headersH.length < newHeaders.length) {
        for (let i = headersH.length; i < newHeaders.length; i++) {
          shh.getRange(1, i + 1).setValue(newHeaders[i]);
          shh.getRange(1, i + 1)
            .setFontWeight('bold').setBackground('#1a1a1a').setFontColor('white');
        }
      }
    }
  }

  return { ok: true };
}

