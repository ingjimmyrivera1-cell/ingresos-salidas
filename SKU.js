// Constantes de configuración
const CONFIG = {
  ID_HOJA: '1WTpwX9BWZ7FP0Q-INPv2EXS5O5D9CPimmTElRebnLs4',
  HOJA_ORIGEN: 'SKU',
  HOJA_TALLAS: 'Talla',
  RANGO_DATOS: 'A2:B6',
  CELDA_MINIMO: 'E3',
  CELDA_MAXIMO: 'G3'
};

function agregar_sku() {
  const ui = SpreadsheetApp.getUi();
  
  try {
    // Abrir hojas
    const spreadsheet = SpreadsheetApp.openById(CONFIG.ID_HOJA);
    const hojaOrigen = spreadsheet.getSheetByName(CONFIG.HOJA_ORIGEN);
    const hojaTallas = spreadsheet.getSheetByName(CONFIG.HOJA_TALLAS);
    
    if (!hojaOrigen || !hojaTallas) {
      throw new Error("Hoja 'SKU' o 'Talla' no encontrada.");
    }

    // Leer datos
    const datos = hojaOrigen.getRange(CONFIG.RANGO_DATOS).getValues();
    const datosMap = Object.fromEntries(datos.filter(fila => fila[0]).map(fila => [fila[0], fila[1]]));
    
    const datosParaTabla = {
      Proveedor: datosMap['Proveedor'] || '',
      Producto: datosMap['Producto'] || '',
      PrecioDocenaCosto: datosMap['Precio Docena Costo'] || ''
    };

    // Validar datos obligatorios
    if (!datosParaTabla.Proveedor || !datosParaTabla.Producto || !datosParaTabla.PrecioDocenaCosto) {
      ui.alert("Faltan datos necesarios en las filas A2:B6.");
      return;
    }

    // Validar que Precio Docena Costo sea numérico
    if (isNaN(Number(datosParaTabla.PrecioDocenaCosto))) {
      ui.alert("El campo 'Precio Docena Costo' debe ser un valor numérico.");
      return;
    }

    // Leer límites
    const limiteMinimo = hojaOrigen.getRange(CONFIG.CELDA_MINIMO).getValue();
    const limiteMaximo = hojaOrigen.getRange(CONFIG.CELDA_MAXIMO).getValue();

    // Validar límites vacíos
    if (limiteMinimo === '' || limiteMaximo === '' || limiteMinimo == null || limiteMaximo == null) {
      const ultimaFila = hojaOrigen.getLastRow() + 1;
      if (ultimaFila > hojaOrigen.getMaxRows()) {
        hojaOrigen.insertRowsAfter(hojaOrigen.getLastRow(), 1);
      }
      hojaOrigen.getRange(ultimaFila, 1, 1, 3).setValues([[
        datosParaTabla.Proveedor,
        datosParaTabla.Producto,
        datosParaTabla.PrecioDocenaCosto
      ]]);
      ui.alert("Los límites están vacíos. El producto se ha copiado tal cual.");
      return;
    }

    // Verificar si el producto contiene "Talla" y extraer la talla existente
    const productoBase = datosParaTabla.Producto;
    const match = productoBase.match(/^(.*?)\s*Talla\s*([\w-]+)?\s*(.*)$/i);
    if (!match) {
      ui.alert('El producto no contiene la palabra "Talla" en un formato válido.');
      return;
    }

    const textoBase = match[1].trim();
    const tallaExistente = match[2] ? match[2].trim() : '';
    const textoAdicional = match[3] ? match[3].trim() : '';
    const iteraciones = [];

    // CASO 1: Límites iguales (solo una iteración)
    if (limiteMinimo.toString().toUpperCase().trim() === limiteMaximo.toString().toUpperCase().trim()) {
      const productoIterado = tallaExistente
        ? productoBase.replace(tallaExistente, limiteMinimo.toString().trim())
        : `${textoBase} Talla ${limiteMinimo.toString().trim()} ${textoAdicional}`.trim();
      
      iteraciones.push([
        datosParaTabla.Proveedor,
        productoIterado,
        datosParaTabla.PrecioDocenaCosto
      ]);
    }
    // CASO 2: Tallas numéricas (iterar de 2 en 2)
    else if (!isNaN(limiteMinimo) && !isNaN(limiteMaximo)) {
      const inicio = parseInt(limiteMinimo, 10);
      const fin = parseInt(limiteMaximo, 10);

      if (inicio > fin) {
        ui.alert("El límite mínimo no puede ser mayor que el máximo.");
        return;
      }

      for (let talla = inicio; talla <= fin; talla += 2) {
        const productoIterado = tallaExistente
          ? productoBase.replace(tallaExistente, talla.toString())
          : `${textoBase} Talla ${talla} ${textoAdicional}`.trim();
        
        iteraciones.push([
          datosParaTabla.Proveedor,
          productoIterado,
          datosParaTabla.PrecioDocenaCosto
        ]);
      }
    }
    // CASO 3: Tallas especiales (iterar según tabla de tallas)
    else {
      // Leer la tabla de tallas
      const tallas = hojaTallas.getRange(1, 1, hojaTallas.getLastRow(), 3).getValues();
      let columnaTallas = -1;
      let tallasColumna = [];

      // Buscar la columna que contiene ambos límites
      for (let col = 0; col < tallas[0].length; col++) {
        const grupoTallas = tallas.map(fila => fila[col]?.toString().toUpperCase().trim()).filter(Boolean);
        const limMinStr = limiteMinimo.toString().toUpperCase().trim();
        const limMaxStr = limiteMaximo.toString().toUpperCase().trim();
        
        if (grupoTallas.includes(limMinStr) && grupoTallas.includes(limMaxStr)) {
          columnaTallas = col;
          tallasColumna = grupoTallas;
          break;
        }
      }

      if (columnaTallas === -1) {
        ui.alert(`Los límites "${limiteMinimo}" y "${limiteMaximo}" no están en el mismo grupo de tallas.`);
        return;
      }

      const indiceInicio = tallasColumna.indexOf(limiteMinimo.toString().toUpperCase().trim());
      const indiceFin = tallasColumna.indexOf(limiteMaximo.toString().toUpperCase().trim());

      if (indiceInicio === -1 || indiceFin === -1) {
        ui.alert(`Los límites "${limiteMinimo}" y "${limiteMaximo}" no son válidos.`);
        return;
      }

      if (indiceInicio > indiceFin) {
        ui.alert(`Los límites "${limiteMinimo}" y "${limiteMaximo}" están fuera de orden.`);
        return;
      }

      // Iterar según el orden de la tabla de tallas
      for (let i = indiceInicio; i <= indiceFin; i++) {
        const talla = tallasColumna[i];
        const productoIterado = tallaExistente
          ? productoBase.replace(tallaExistente, talla)
          : `${textoBase} Talla ${talla} ${textoAdicional}`.trim();
        
        iteraciones.push([
          datosParaTabla.Proveedor,
          productoIterado,
          datosParaTabla.PrecioDocenaCosto
        ]);
      }
    }

    // Escribir iteraciones
    if (iteraciones.length === 0) {
      ui.alert("No se generaron iteraciones válidas.");
      return;
    }

    const ultimaFila = hojaOrigen.getLastRow() + 1;
    if (ultimaFila + iteraciones.length - 1 > hojaOrigen.getMaxRows()) {
      hojaOrigen.insertRowsAfter(hojaOrigen.getLastRow(), iteraciones.length);
    }
    hojaOrigen.getRange(ultimaFila, 1, iteraciones.length, 3).setValues(iteraciones);
    ui.alert(`Se agregaron ${iteraciones.length} SKUs.`);
    
  } catch (e) {
    ui.alert(`Error: ${e.message}`);
  }
}
/*function agregar_sku() {
  // ID y nombre de la hoja origen
  const idHojaOrigen = '1WTpwX9BWZ7FP0Q-INPv2EXS5O5D9CPimmTElRebnLs4';
  const nombreHojaOrigen = 'SKU';
  const nombreHojaTallas = 'Talla';

  // Abre las hojas
  const hojaOrigen = SpreadsheetApp.openById(idHojaOrigen).getSheetByName(nombreHojaOrigen);
  const hojaTallas = SpreadsheetApp.openById(idHojaOrigen).getSheetByName(nombreHojaTallas);

  // Obtiene el rango de datos base (A2:B6)
  const datos = hojaOrigen.getRange("A2:B6").getValues();

  // Obtiene los límites de las tallas
  let limiteMinimo = hojaOrigen.getRange("E3").getValue();
  let limiteMaximo = hojaOrigen.getRange("G3").getValue();

  // Crear un objeto con los datos en el orden correcto
  const datosParaTabla = {
    "Proveedor": datos.find(fila => fila[0] === 'Proveedor')?.[1] || '',
    "Producto": datos.find(fila => fila[0] === 'Producto')?.[1] || '',
    "Precio Docena Costo": datos.find(fila => fila[0] === 'Precio Docena Costo')?.[1] || ''
  };

  // Verifica que todos los datos necesarios estén presentes
  if (!datosParaTabla["Proveedor"] || !datosParaTabla["Producto"] || !datosParaTabla["Precio Docena Costo"]) {
    SpreadsheetApp.getUi().alert("Faltan datos necesarios en las filas A2:B6. Verifica que todas las cabeceras y valores estén completos.");
    return;
  }

  // Si los límites no tienen información, copiar el producto tal cual
  if (!limiteMinimo && !limiteMaximo) {
    const ultimaFila = hojaOrigen.getLastRow() + 1;
    hojaOrigen.getRange(ultimaFila, 1, 1, 3).setValues([[
      datosParaTabla["Proveedor"], 
      datosParaTabla["Producto"], 
      datosParaTabla["Precio Docena Costo"]
    ]]);
    SpreadsheetApp.getUi().alert("Los límites estan vacias. El producto se ha copiado tal cual.");
    return;
  }

  // Convertir los límites a mayúsculas si son texto
  if (typeof limiteMinimo === 'string') limiteMinimo = limiteMinimo.toUpperCase();
  if (typeof limiteMaximo === 'string') limiteMaximo = limiteMaximo.toUpperCase();

  // Verificar si el producto contiene la palabra "Talla"
  const productoBase = datosParaTabla["Producto"];
  if (!productoBase.includes("Talla")) {
    SpreadsheetApp.getUi().alert('El producto no contiene la palabra "Talla". No se pueden generar iteraciones.');
    return;
  }

  // Separar el texto hasta la palabra "Talla"
  const partesProducto = productoBase.split("Talla");
  const textoBase = partesProducto[0].trim(); // Texto antes de "Talla"

  const iteraciones = [];

  // Caso 1: Lógica para límites numéricos (incremento de 2 en 2)
  if (!isNaN(limiteMinimo) && !isNaN(limiteMaximo)) {
    const inicio = parseInt(limiteMinimo, 10);
    const fin = parseInt(limiteMaximo, 10);

    if (inicio > fin) {
      SpreadsheetApp.getUi().alert("El límite mínimo no puede ser mayor que el máximo.");
      return;
    }

    for (let talla = inicio; talla <= fin; talla += 2) {
      iteraciones.push([
        datosParaTabla["Proveedor"], 
        `${textoBase} Talla ${talla}`.trim(), 
        datosParaTabla["Precio Docena Costo"]
      ]);
    }
  } 
  // Caso 2: Lógica para límites basados en la tabla de tallas
  else {
    const tallas = hojaTallas.getDataRange().getValues();
    let columnaTallas = -1;
    let tallasColumna = [];

    for (let col = 0; col < tallas[0].length; col++) {
      const grupoTallas = tallas.map(fila => fila[col]?.toString().toUpperCase().trim()).filter(Boolean);
      if (grupoTallas.includes(limiteMinimo.toString()) && grupoTallas.includes(limiteMaximo.toString())) {
        columnaTallas = col;
        tallasColumna = grupoTallas;
        break;
      }
    }

    if (columnaTallas === -1) {
      SpreadsheetApp.getUi().alert(`Los límites proporcionados ("${limiteMinimo}" y "${limiteMaximo}") no están en el mismo grupo de tallas.`);
      return;
    }

    const indiceInicio = tallasColumna.indexOf(limiteMinimo.toString());
    const indiceFin = tallasColumna.indexOf(limiteMaximo.toString());

    if (indiceInicio === -1 || indiceFin === -1 || indiceInicio > indiceFin) {
      SpreadsheetApp.getUi().alert(`Los límites proporcionados no son válidos o están fuera de orden: "${limiteMinimo}" - "${limiteMaximo}".`);
      return;
    }

    const tallasFiltradas = tallasColumna.slice(indiceInicio, indiceFin + 1);

    tallasFiltradas.forEach(talla => {
      iteraciones.push([
        datosParaTabla["Proveedor"], 
        `${textoBase} Talla ${talla}`.trim(), 
        datosParaTabla["Precio Docena Costo"]
      ]);
    });
  }

  // Define el rango donde se agregarán las iteraciones en la hoja (A:C)
  const ultimaFila = hojaOrigen.getLastRow() + 1;
  const rangoDestino = hojaOrigen.getRange(ultimaFila, 1, iteraciones.length, iteraciones[0].length);

  // Copia las iteraciones en la hoja origen
  rangoDestino.setValues(iteraciones);
}
*/










function crear_sku() {
  // ID y nombre de la hoja origen
  const idHojaOrigen = '1WTpwX9BWZ7FP0Q-INPv2EXS5O5D9CPimmTElRebnLs4';
  const nombreHojaOrigen = 'SKU';
  
  // ID y nombre de la hoja destino
  const idHojaDestino = '1mX54NQJkdWjLDtUsbdgIq30PoCTP1QKP4inbDDL19FE';
  const nombreHojaDestino = 'Stock Keeping Unit(SKU)';

  // Obtener la UI para mostrar alertas
  const ui = SpreadsheetApp.getUi();
  
  // Abre la hoja origen y obtiene el rango de datos
  const hojaOrigen = SpreadsheetApp.openById(idHojaOrigen).getSheetByName(nombreHojaOrigen);
  const datosOrigen = hojaOrigen.getRange("A13:C").getValues();

  // Filtrar las filas no vacías
  const datosValidos = datosOrigen.filter(fila => fila.some(celda => celda !== ''));
  
  if (datosValidos.length === 0) {
    ui.alert("El rango origen está vacío. No se agregaron datos a la hoja destino.");
    return;
  }

  // Abre la hoja destino
  const hojaDestino = SpreadsheetApp.openById(idHojaDestino).getSheetByName(nombreHojaDestino);

  // Obtener los valores de la columna B (Producto) en la hoja destino
  const productosDestino = hojaDestino.getRange("B2:B" + hojaDestino.getLastRow()).getValues().flat();

  // Filtrar solo los datos cuyo Producto no exista en la hoja destino
  const datosNuevos = datosValidos.filter(fila => !productosDestino.includes(fila[1])); // Columna B del origen

  if (datosNuevos.length === 0) {
    ui.alert("Todos los productos del origen ya existen en la hoja destino. No se agregó nada.");
    return;
  }

// Obtener la fecha y hora actual en Perú (UTC-5)
const fechaCreacion = Utilities.formatDate(new Date(), "GMT-05:00", "dd/MM/yyyy HH:mm");

// Ajustar los datos al formato de la tabla destino (omitimos la columna de precio unitario)
const datosFormatoDestino = datosNuevos.map(fila => [
  fila[0], // Proveedor (columna A del origen)
  fila[1], // Producto (columna B del origen)
  fechaCreacion, // Fecha de creación en lugar de Categoría predeterminada
  "Subcategoría predeterminada", // SubCategoria (puede adaptarse según el caso)
  "Marca predeterminada", // Marca (puede adaptarse según el caso)
  fila[2] // Precio Docena Costo (columna C del origen)
]);

  // Obtiene la última fila ocupada en la hoja destino para agregar datos al final sin reemplazar
  const ultimaFilaDestino = hojaDestino.getLastRow() + 1;
  
  // Define el rango de destino donde se copiarán los datos
  const rangoDestino = hojaDestino.getRange(ultimaFilaDestino, 2, datosFormatoDestino.length, datosFormatoDestino[0].length);
  
  // Copia los datos formateados de la hoja origen al destino
  rangoDestino.setValues(datosFormatoDestino);
  
  // Borra el contenido del rango especificado en la hoja origen
  hojaOrigen.getRange("A13:C" + (12 + datosValidos.length)).clearContent();
  
  ui.alert("SKU(s) creados exitosamente 😁");
}


function limpiar_sku() {
  // Obtiene la hoja activa
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("SKU");

  // Obtiene todos los datos desde la fila 21 hacia abajo
  const datos = hoja.getRange("A13:A" + hoja.getLastRow()).getValues();

  // Encuentra la última fila con datos no vacíos
  let ultimaFilaConDatos = datos.length + 13; // Supone que todas las filas tienen datos
  for (let i = datos.length - 1; i >= 0; i--) {
    if (datos[i][0] !== "") {
      ultimaFilaConDatos = i + 21; // Fila real considerando el rango desde 21
      break;
    }
  }

  // Verifica si hay datos para limpiar
  if (ultimaFilaConDatos <= 13) {
    console.log("No hay datos que limpiar.");
    return;
  }

  // Define el rango a limpiar desde la fila 21 hasta la última fila con datos
  const rangoALimpiar = hoja.getRange(13, 1, ultimaFilaConDatos - 13, hoja.getLastColumn() - 1);

  // Borra el contenido del rango especificado
  rangoALimpiar.clearContent();

  console.log(`Se ha limpiado la información desde la fila 13 hasta la fila ${ultimaFilaConDatos}.`);
}



