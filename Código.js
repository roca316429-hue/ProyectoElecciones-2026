function doGet() {
return HtmlService.createTemplateFromFile('index')
.evaluate()
.setTitle('Control de Acceso')
.addMetaTag('viewport', 'width=device-width, initial-scale=1');
}




function registrarDispositivo(id, ubi, punto, coords) {
var ss = SpreadsheetApp.getActiveSpreadsheet();
var hoja = ss.getSheetByName('Equipos');
// 1. Validar existencia de la hoja
if (!hoja) {
return { success: false, message: "Error: No se encuentra la hoja 'Equipos'" };
}

// 2. Validación básica de datos
if (!id || !ubi || !punto) {
return { success: false, message: "Error: Datos incompletos para el registro." };
}

// 3. Bloqueo de escritura (evita conflictos si dos usuarios registran a la vez)
var lock = LockService.getScriptLock();
try {
lock.waitLock(10000); // Espera hasta 10 segundos por el turno de escritura
// 4. Registro: Columna A=Fecha, B=ID, C=Ubi, D=Punto, E=Coords
// IMPORTANTE: Asegúrate de que el orden coincida con tus columnas
hoja.appendRow([new Date(), id, ubi, punto, coords]);
return { success: true, message: "Registro exitoso." };
} catch (e) {
return { success: false, message: "Error al escribir en la hoja: " + e.toString() };
} finally {
lock.releaseLock();
}
}


function obtenerOpciones(estado, ciudad) {
var ss = SpreadsheetApp.getActiveSpreadsheet();
var hoja = ss.getSheetByName('datos');
if (!hoja) return ["Error: Hoja 'datos' no encontrada"];
var datos = hoja.getDataRange().getValues();
var listaFiltrada = [];
// Asumimos que los datos empiezan en la fila 2 (índice 1) para saltar encabezados
for (var i = 1; i < datos.length; i++) {
var filaEstado = String(datos[i][0]).trim().toUpperCase(); // Columna A
var filaCiudad = String(datos[i][1]).trim().toUpperCase(); // Columna B
var valorC = datos[i][2]; // Columna C (lo que queremos mostrar)
// Comparamos (usamos toUpperCase para evitar errores de mayúsculas/minúsculas)
if (filaEstado === estado.toUpperCase() && filaCiudad === ciudad.toUpperCase()) {
if (valorC) listaFiltrada.push(valorC);
}
}
return listaFiltrada.length > 0 ? listaFiltrada : ["No hay datos para esta ubicación"];
}

function esCerca(lat1, lon1, lat2, lon2) {
// Diferencia máxima para 2 metros aprox
var margen = 0.00003;
return Math.abs(lat1 - lat2) < margen && Math.abs(lon1 - lon2) < margen;
}





function validarDispositivo(id, ubi, punto, coords) {
var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Equipos');
var datos = hoja.getDataRange().getValues();
var idForm = String(id).trim();
var coordsForm = String(coords).trim(); // Aseguramos que sea string

for (var i = 1; i < datos.length; i++) {
// Columna B=ID (index 1), C=Ubi, D=Punto, E=Coords (asumiendo que coords están en E, ajusta si es F)
var idEnHoja = String(datos[i][1]).trim();
var coordsEnHoja = String(datos[i][4] || "").trim(); // Ajusta este índice [4] si coords están en otra columna

// CASO 1: ID coincide
if (idEnHoja === idForm) {
// CASO 1.1: El ID existe Y las coordenadas coinciden exactamente -> RECONOCIDO
if (coordsEnHoja === coordsForm) {
return { status: "RECONOCIDO", mensaje: "Dispositivo reconocido." };
}
// CASO 1.2: El ID existe PERO las coordenadas son distintas -> BLOQUEADO
else {
return { status: "BLOQUEADO", mensaje: "Error: Este ID ya está asignado a otra ubicación." };
}
}
}

// CASO 2: El ID no existe en la hoja -> NUEVO
return { status: "NUEVO", mensaje: "Disponible" };
}


function buscarCoordenadasPorNombre(nombrePunto) {
var ss = SpreadsheetApp.getActiveSpreadsheet();
var hoja = ss.getSheetByName('datos');
var datos = hoja.getDataRange().getValues();
// Limpiamos el nombre buscado
var nombreBuscado = String(nombrePunto).trim().toUpperCase();
Logger.log("Buscando: '" + nombreBuscado + "'");

for (var i = 1; i < datos.length; i++) {
var nombreEnHoja = String(datos[i][2]).trim().toUpperCase();
// Solo para diagnóstico:
// Logger.log("Comparando con: '" + nombreEnHoja + "'");

if (nombreEnHoja === nombreBuscado) {
Logger.log("¡Encontrado! Valor: " + datos[i][3]);
return datos[i][3]; // Retorna la columna D
}
}
for (var i = 1; i < datos.length; i++) {
var nombreEnHoja = String(datos[i][2]).trim().toUpperCase();
if (nombreEnHoja === nombreBuscado) {
// ESTA LÍNEA ES LA CLAVE:
Logger.log("Fila encontrada completa: " + JSON.stringify(datos[i]));
return datos[i][3];
}
}




Logger.log("No se encontró coincidencia para: " + nombreBuscado);
return "No hallado";
}
function obtenerSiguienteId(ubicacion, puntoVotacion) {
var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Equipos');
var datos = hoja.getDataRange().getValues();
var idsExistentes = [];

// Recorremos la hoja (asumiendo encabezados en fila 0)
for (var i = 1; i < datos.length; i++) {
var filaUbi = String(datos[i][2]); // Columna C (Índice 2)
var filaPunto = String(datos[i][3]); // Columna D (Índice 3)
var idActual = Number(datos[i][1]); // Columna b (Índice 1)

// Filtramos por ubicación y punto seleccionado
if (filaUbi.trim().toUpperCase() === ubicacion.trim().toUpperCase() &&
filaPunto.trim().toUpperCase() === puntoVotacion.trim().toUpperCase()) {
idsExistentes.push(idActual);
}
}

// Si hay IDs, tomamos el mayor y sumamos 1. Si no, empezamos en 1.
return idsExistentes.length > 0 ? Math.max(...idsExistentes) + 1 : 1;
}

function verificarCapacidadYObtenerId(ubi, punto, id) {
var ss = SpreadsheetApp.getActiveSpreadsheet();
var hojaEquipos = ss.getSheetByName('Equipos');
var hojaDatos = ss.getSheetByName('datos');
var datosEquipos = hojaEquipos.getDataRange().getValues();
var datosCap = hojaDatos.getDataRange().getValues();
var puntoForm = String(punto).trim().toUpperCase();
var idForm = String(id).trim();

// 1. ¿Es un reingreso? (Si ya existe, es válido, no importa si está lleno)
for (var i = 1; i < datosEquipos.length; i++) {
if (String(datosEquipos[i][1]).trim() === idForm && String(datosEquipos[i][3]).trim().toUpperCase() === puntoForm) {
return { status: "EXISTE" }; // Es un usuario legítimo volviendo
}
}

// 2. Si no es reingreso, validamos cupo
var maxMesas = 0;
for (var j = 1; j < datosCap.length; j++) {
if (String(datosCap[j][2]).trim().toUpperCase() === puntoForm) {
maxMesas = Number(datosCap[j][3]);
break;
}
}
var mesasActuales = 0;
for (var k = 1; k < datosEquipos.length; k++) {
if (String(datosEquipos[k][3]).trim().toUpperCase() === puntoForm) {
mesasActuales++;
}
}

if (mesasActuales >= maxMesas) {
return { status: "LLENO", mensaje: "Este punto ya no permite más mesas. Máximo: " + maxMesas };
}
return { status: "OK" };
}





function procesarRegistro(idMesa, ubi, punto, coords) {
// 1. Validaciones iniciales
if (!idMesa || String(idMesa).trim() === "") {
return { status: "ERROR", message: "El ID de la mesa es obligatorio." };
}
// Validar si llegaron coordenadas del navegador
if (!coords || coords === "" || coords === "undefined") {
return { status: "ERROR", message: "No se pudo obtener la ubicación GPS. Por favor, activa el GPS." };
}

var ss = SpreadsheetApp.getActiveSpreadsheet();
var hojaEquipos = ss.getSheetByName('Equipos');
var hojaDatos = ss.getSheetByName('datos');
var datosEquipos = hojaEquipos.getDataRange().getValues();
var datosCap = hojaDatos.getDataRange().getValues();
var idForm = String(idMesa).trim();
var puntoForm = String(punto).trim().toUpperCase();

// 2. REINGRESO Y VALIDACIÓN GEOGRÁFICA
for (var i = 1; i < datosEquipos.length; i++) {
var idHoja = String(datosEquipos[i][1]).trim();
var puntoHoja = String(datosEquipos[i][3]).trim().toUpperCase();
if (idHoja === idForm && puntoHoja === puntoForm) {
var coordsHojaRaw = String(datosEquipos[i][4]);
var coordsFormRaw = String(coords);
// AQUÍ DEFINES TU MARGEN
// 0.000500 equivale aproximadamente a unos 50-55 metros a la redonda
var MARGEN_DESEADO = 0.020500;
if (estaEnRango(coordsHojaRaw, coordsFormRaw, MARGEN_DESEADO)) {
console.log("Reingreso validado por rango de coordenadas.");
return { status: "SUCCESS", message: "Dispositivo reconocido.", rowNumber: (i + 1) };
} else {
return { status: "ERROR", message: "Acceso denegado: Dispositivo fuera de la ubicación permitida (rango excedido)." };
}

// ---------------------------
}
}

// 3. VALIDACIÓN DE CUPO (Si no es reingreso)
var maxMesas = 0;
var encontradoEnDatos = false;
for (var j = 1; j < datosCap.length; j++) {
if (String(datosCap[j][2]).trim().toUpperCase() === puntoForm) {
maxMesas = Number(datosCap[j][3]);
encontradoEnDatos = true;
break;
}
}
if (!encontradoEnDatos) {
return { status: "ERROR", message: "Error: Punto de votación no encontrado." };
}
var mesasActuales = 0;
for (var k = 1; k < datosEquipos.length; k++) {
if (String(datosEquipos[k][3]).trim().toUpperCase() === puntoForm) {
mesasActuales++;
}
}

if (mesasActuales < maxMesas) {
hojaEquipos.appendRow([new Date(), idMesa, ubi, punto, coords]);
return { status: "SUCCESS", message: "Registro exitoso.", rowNumber: hojaEquipos.getLastRow() };
} else {
return { status: "ERROR", message: "Este punto ya no permite más mesas." };
}
}

// --- FUNCIÓN AUXILIAR DE GEOCÁLCULO ---
/**
* Valida si las coordenadas están dentro de un rango de milésimas
* @param {string} coords1 - Coordenadas registradas (lat,lon)
* @param {string} coords2 - Coordenadas actuales (lat,lon)
* @param {number} margen - El margen en grados decimales (ej: 0.000500)
*/
function estaEnRango(coords1, coords2, margen) {
try {
var c1 = coords1.split(",");
var c2 = coords2.split(",");
// Convertimos a números
var lat1 = parseFloat(c1[0]);
var lon1 = parseFloat(c1[1]);
var lat2 = parseFloat(c2[0]);
var lon2 = parseFloat(c2[1]);
// Calculamos la diferencia absoluta
var diffLat = Math.abs(lat1 - lat2);
var diffLon = Math.abs(lon1 - lon2);
// Retorna true si ambas diferencias están dentro del margen
return (diffLat <= margen && diffLon <= margen);
} catch(e) {
return false; // Si falla el formato, rechazamos el acceso
}
}

//------------------------------------fase 2--------------------------------------------
/**
* Obtiene la lista de candidatos/opciones de la fila asignada.
*/
function obtenerTarjetonElectoral(rowNumber) {
var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Equipos');
var lastCol = hoja.getLastColumn();
// Leemos encabezados (fila 1) y valores (fila seleccionada)
var encabezados = hoja.getRange(1, 8, 1, lastCol - 7).getValues()[0];
var imagenes = hoja.getRange(rowNumber, 8, 1, lastCol - 7).getValues()[0];
var lista = [];
for (var i = 0; i < imagenes.length; i++) {
var url = String(imagenes[i]).trim();
if (url !== "") {
lista.push({
nombre: String(encabezados[i]),
url: url,
columna: 8 + i // Índice real en la hoja (A=1, B=2...)
});
}
}
return lista;
}

/**
* Registra el voto en la celda correspondiente
*/
function registrarVoto(filaRecibida, cedula, indexCandidato) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hoja = ss.getSheetByName('Equipos');
    
    if (!hoja) {
      throw new Error("No se encontró la hoja 'Equipos'.");
    }

    var fila = parseInt(filaRecibida);
    var index = parseInt(indexCandidato);

    Logger.log("--- PROCESANDO VOTO ---");
    Logger.log("Fila destino (Sitio): " + fila);
    Logger.log("Índice de candidato: " + index);

    // 1. Registro de cédula (Columna 6 / F)
    var celdaHistorial = hoja.getRange(fila, 6);
    var historialActual = String(celdaHistorial.getValue() || "");
    celdaHistorial.setValue(historialActual + cedula + "-");

    // 2. Suma de Voto en la FILA DINÁMICA
    // 8 es la columna H. 
    // USAMOS 'fila' EN LUGAR DE '13' PARA QUE SEA EL SITIO CORRECTO
    var colDestino = 8 + index;
    var celdaVoto = hoja.getRange(fila, colDestino);
    
    var valorActual = parseInt(celdaVoto.getValue()) || 0;
    var nuevoValor = valorActual + 1;
    
    Logger.log("Escribiendo en: " + celdaVoto.getA1Notation() + " (Fila " + fila + ", Col " + colDestino + ")");
    Logger.log("Nuevo valor: " + nuevoValor);
    
    celdaVoto.setValue(nuevoValor);

    // Fuerza la escritura inmediata
    SpreadsheetApp.flush();

    return "OK";

  } catch (e) {
    Logger.log("ERROR: " + e.toString());
    return "Error: " + e.toString();
  }
}

function calcularDistanciaEnMetros(lat1, lon1, lat2, lon2) {
var R = 6371000; // Radio de la Tierra en metros
var dLat = (lat2 - lat1) * Math.PI / 180;
var dLon = (lon2 - lon1) * Math.PI / 180;
var a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
Math.cos(lat1 * Math.PI / 180) * Math.cos(lat2 * Math.PI / 180) *
Math.sin(dLon / 2) * Math.sin(dLon / 2);
var c = 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
return R * c; // Distancia en metros
}


function verificarCiudadano(cedula) {
var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Equipos');
var datos = hoja.getDataRange().getValues();
var cedulaBuscada = String(cedula).trim();
// 1. PRIMERO: Buscamos si ya votó en cualquier fila
for (var i = 1; i < datos.length; i++) {
var filaActual = datos[i];
var historialVotos = String(filaActual[5]).trim(); // Columna F
var puesto = filaActual[3]; // Columna D
// Verificamos si la cédula está en el historial de esta fila
var regex = new RegExp("(^|-)" + cedulaBuscada + "(-|$)", "g");
if (historialVotos !== "" && regex.test(historialVotos)) {
return { status: 'ALREADY_VOTED', puesto: puesto };
}
}

// 2. SEGUNDO: Si no ha votado, buscamos dónde está activo
for (var i = 1; i < datos.length; i++) {
var cedulaEnFila = String(datos[i][6]).trim(); // Columna G
if (cedulaEnFila === cedulaBuscada) {
return { status: 'ACTIVE', fila: i + 1 };
}
}
return { status: 'NOT_FOUND' };
}



function obtenerTarjetonElectoral(fila) {
var ss = SpreadsheetApp.getActiveSpreadsheet();
var hojaEquipos = ss.getSheetByName('Equipos');
if (!hojaEquipos) {
Logger.log("Error: La hoja 'Equipos' no existe.");
return [];
}

// 1. Obtenemos los enlaces de la fila 3, desde la columna H (8) hacia la derecha
// getRange(fila, columna, número_filas, número_columnas)
var filaDatos = hojaEquipos.getRange(3, 8, 1, 50).getValues()[0];
var candidatos = [];

// 2. Recorremos la fila horizontalmente
for (var i = 0; i < filaDatos.length; i++) {
var url = filaDatos[i];

// Si la celda está vacía, dejamos de buscar (llegamos al final)
if (url === "" || url === null) {
break;
}

// Agregamos el candidato
candidatos.push({
nombre: "Candidato " + (i + 1),
url: url
});
}

Logger.log("Candidatos encontrados en la fila 3 de 'Equipos': " + candidatos.length);
return candidatos;
}




//"1mSIP9osCz4LwoUElyfCMzE7vDF09pULM"
function guardarFotoEnDrive(dataURL, cedula) {
  var folderId = "1mSIP9osCz4LwoUElyfCMzE7vDF09pULM"; 
  try {
    var blob = Utilities.newBlob(Utilities.base64Decode(dataURL.split(',')[1]), MimeType.JPEG, "Voto_" + cedula + ".jpg");
    DriveApp.getFolderById(folderId).createFile(blob);
    return "OK";
  } catch (e) {
    return e.toString(); // Esto nos dirá exactamente qué falla
  }
}

function probarPermisosDrive() {
  // Intentamos listar la raíz de Drive para obligar a Google a pedir autorización
  var files = DriveApp.getFiles();
  if (files.hasNext()) {
    Logger.log("¡Permisos concedidos correctamente!");
  }
}













