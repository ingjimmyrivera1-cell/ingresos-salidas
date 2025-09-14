function agregar_producto() {
  const idHojaOrigen = '1WTpwX9BWZ7FP0Q-INPv2EXS5O5D9CPimmTElRebnLs4';
  const nombreHojaOrigen = 'Producto';
  const nombreHojaTallas = 'Talla';

  const hojaOrigen = SpreadsheetApp.openById(idHojaOrigen).getSheetByName(nombreHojaOrigen);
  const hojaTallas = SpreadsheetApp.openById(idHojaOrigen).getSheetByName(nombreHojaTallas);

  const datos = hojaOrigen.getRange("A2:B16").getValues();
  let limiteMinimo = hojaOrigen.getRange("G2").getValue();
  let limiteMaximo = hojaOrigen.getRange("I2").getValue();

  const datosParaTabla = {
    "Categoria": datos.find(fila => fila[0] === 'Categoria')?.[1] || '',
    "Marca": datos.find(fila => fila[0] === 'Marca')?.[1] || '',
    "Diseño": datos.find(fila => fila[0] === 'Diseño')?.[1] || '',
    "SubCategoria": datos.find(fila => fila[0] === 'SubCategoria')?.[1] || '',
    "Tamaño": datos.find(fila => fila[0] === 'Tamaño')?.[1] || '',
    "Genero": datos.find(fila => fila[0] === 'Genero')?.[1] || '',
    "Campaña": datos.find(fila => fila[0] === 'Campaña')?.[1] || ''
  };

  if (!datosParaTabla["Categoria"] || !datosParaTabla["Marca"] || !datosParaTabla["SubCategoria"] || !datosParaTabla["Campaña"]) {
    SpreadsheetApp.getUi().alert("Faltan datos necesarios en las filas A2:B16. Verifica que todas las cabeceras y valores estén completos.");
    return;
  }

  if (!limiteMinimo && !limiteMaximo) {
    agregarSinIteraciones(hojaOrigen, datosParaTabla);
    return;
  }

  if (typeof limiteMinimo === 'string') limiteMinimo = limiteMinimo.toUpperCase().trim();
  if (typeof limiteMaximo === 'string') limiteMaximo = limiteMaximo.toUpperCase().trim();

  if (datosParaTabla["Tamaño"] === "Tallas Surtidas") {
    if (!isNaN(limiteMinimo) && !isNaN(limiteMaximo)) {
      // Iterar numéricamente con incremento de 2
      const inicio = parseInt(limiteMinimo, 10);
      const fin = parseInt(limiteMaximo, 10);

      if (inicio > fin) {
        SpreadsheetApp.getUi().alert("El límite mínimo no puede ser mayor que el máximo.");
        return;
      }

      const iteraciones = [];
      for (let talla = inicio; talla <= fin; talla += 2) {
        const textoProducto = construirProducto(datosParaTabla, `Talla ${talla}`);
        iteraciones.push(textoProducto);
      }
      agregarIteraciones(hojaOrigen, iteraciones);
    } else {
      // Buscar tallas en grupos de la hoja "Talla"
      const tallas = hojaTallas.getDataRange().getValues();
      const grupoTallas = encontrarGrupoDeTallas(tallas, limiteMinimo, limiteMaximo);

      if (!grupoTallas) {
        SpreadsheetApp.getUi().alert(`Los límites proporcionados ("${limiteMinimo}" y "${limiteMaximo}") no están en el mismo grupo de tallas.`);
        return;
      }

      const { indiceInicio, indiceFin, tallas: grupo } = grupoTallas;

      if (indiceInicio > indiceFin) {
        SpreadsheetApp.getUi().alert(`El límite mínimo "${limiteMinimo}" está después del máximo "${limiteMaximo}". Verifica los datos.`);
        return;
      }

      const iteraciones = grupo.slice(indiceInicio, indiceFin + 1).map(talla =>
        construirProducto(datosParaTabla, `Talla ${talla}`)
      );
      agregarIteraciones(hojaOrigen, iteraciones);
    }
  } else {
    agregarSinIteraciones(hojaOrigen, datosParaTabla);
  }
}

function encontrarGrupoDeTallas(tallas, limiteMinimo, limiteMaximo) {
  for (let col = 0; col < tallas[0].length; col++) {
    const grupoActual = tallas.map(fila => fila[col]?.toString().toUpperCase().trim()).filter(Boolean);

    if (grupoActual.includes(limiteMinimo) && grupoActual.includes(limiteMaximo)) {
      return {
        tallas: grupoActual,
        indiceInicio: grupoActual.indexOf(limiteMinimo),
        indiceFin: grupoActual.indexOf(limiteMaximo)
      };
    }
  }
  return null;
}

function construirProducto(datos, detalleTalla = '') {
  const textoProducto = [
    datos["Categoria"],
    datos["Marca"],
    datos["Diseño"],
    datos["SubCategoria"],
    detalleTalla.trim(),
    datos["Genero"]
  ].filter(valor => valor && valor.trim() !== '').join(' ');

  return [
    textoProducto,
    datos["Categoria"],
    datos["SubCategoria"],
    datos["Campaña"]
  ];
}

function agregarIteraciones(hoja, iteraciones) {
  const ultimaFila = hoja.getLastRow() + 1;
  const rangoDestino = hoja.getRange(ultimaFila, 2, iteraciones.length, 4);
  rangoDestino.setValues(iteraciones);
}

function agregarSinIteraciones(hoja, datos) {
  const ultimaFila = hoja.getLastRow() + 1;
  const detalleTalla = datos["Tamaño"] ? datos["Tamaño"] : ''; // Incluye "Tamaño" si existe
  const textoProducto = construirProducto(datos, detalleTalla);
  hoja.getRange(ultimaFila, 2, 1, 4).setValues([textoProducto]);
  SpreadsheetApp.getUi().alert("El producto se ha copiado tal cual sin iteraciones.");
}

function crear_producto() {
  // ID y nombre de la hoja origen
  const idHojaOrigen = '1WTpwX9BWZ7FP0Q-INPv2EXS5O5D9CPimmTElRebnLs4';
  const nombreHojaOrigen = 'Producto';
  
  // ID y nombre de la hoja destino
  const idHojaDestino = '1mX54NQJkdWjLDtUsbdgIq30PoCTP1QKP4inbDDL19FE';
  const nombreHojaDestino = 'D_Producto';

  // Obtener la UI para mostrar alertas
  const ui = SpreadsheetApp.getUi();
  
  // Abre la hoja origen y obtiene el rango de datos
  const hojaOrigen = SpreadsheetApp.openById(idHojaOrigen).getSheetByName(nombreHojaOrigen);
  const datosOrigen = hojaOrigen.getRange("B20:E").getValues();

  // Filtrar filas que contengan datos (al menos una celda no vacía)
  const datosFiltrados = datosOrigen.filter(fila => fila.some(celda => celda !== ''));

  // Verificar si hay datos filtrados
  if (datosFiltrados.length === 0) {
    ui.alert("El rango origen está vacío. No se agregaron datos a la hoja destino.");
    return;
  }

  // Añadir una columna con la fecha y hora actual
  const fechaActual = new Date();
  const fechaFormato = Utilities.formatDate(fechaActual, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm:ss");
  const datosConFecha = datosFiltrados.map(fila => [...fila, fechaFormato]);

  // Abre la hoja destino
  const hojaDestino = SpreadsheetApp.openById(idHojaDestino).getSheetByName(nombreHojaDestino);

  // Encuentra la última fila vacía en la hoja destino
  const ultimaFilaDestino = hojaDestino.getLastRow();
  const filaInicioPegado = ultimaFilaDestino + 1;

  // Pegar los datos con la columna de fecha en la hoja destino
  hojaDestino.getRange(filaInicioPegado, 2, datosConFecha.length, datosConFecha[0].length).setValues(datosConFecha);

  // Limpiar los datos en el rango origen
  hojaOrigen.getRange("B20:E").clearContent();

  // Confirmar al usuario
  ui.alert(`Se copiaron ${datosConFecha.length} filas a la hoja destino.`);
}

function limpiar_producto() {
  // Obtiene la hoja activa
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Producto");

  // Obtiene todos los datos desde la fila 21 hacia abajo
  const datos = hoja.getRange("B20:B" + hoja.getLastRow()).getValues();

  // Encuentra la última fila con datos no vacíos
  let ultimaFilaConDatos = datos.length + 20; // Supone que todas las filas tienen datos
  for (let i = datos.length - 1; i >= 0; i--) {
    if (datos[i][0] !== "") {
      ultimaFilaConDatos = i + 21; // Fila real considerando el rango desde 21
      break;
    }
  }

  // Verifica si hay datos para limpiar
  if (ultimaFilaConDatos <= 20) {
    console.log("No hay datos que limpiar.");
    return;
  }

  // Define el rango a limpiar desde la fila 21 hasta la última fila con datos
  const rangoALimpiar = hoja.getRange(20, 2, ultimaFilaConDatos - 20, hoja.getLastColumn() - 1);

  // Borra el contenido del rango especificado
  rangoALimpiar.clearContent();

  console.log(`Se ha limpiado la información desde la fila 21 hasta la fila ${ultimaFilaConDatos}.`);
}

