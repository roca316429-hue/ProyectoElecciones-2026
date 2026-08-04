function llenarCensoContinuo() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName("censo"); // Hoja "censo"

  if (!hoja) {
    SpreadsheetApp.getUi().alert("No se encontró la hoja 'censo'. Créala primero.");
    return;
  }

  const valorInicial = 1000000;
  const totalFilas = 1000; // H1 a H10
  const valoresPorFila = 500; // 500 valores en cada celda

  let valorActual = valorInicial;
  const datos = []; // Array 2D para setValues

  // Ciclo externo: 10 filas
  for (let i = 0; i < totalFilas; i++) {
    let textoCelda = ""; // Acumulamos los 500 valores de esta fila

    // Ciclo interno: 500 sumas por fila
    for (let j = 0; j < valoresPorFila; j++) {
      textoCelda += valorActual + "-";
      valorActual++; // Suma +1 y queda listo para la siguiente fila
    }

    datos.push([textoCelda]); // Agrega la fila al array
  }

  // Escribir todo de una sola vez en H1:H10
  hoja.getRange(1, 8, totalFilas, 1).setValues(datos); // Fila 1, Columna 8=H, 10 filas, 1 columna

  SpreadsheetApp.getActiveSpreadsheet().toast(`Listo! 5000 valores escritos en H1:H10`);
}