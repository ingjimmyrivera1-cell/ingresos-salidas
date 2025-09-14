function agregar_item() {
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const datos = hoja.getRange("A2:B17").getValues();
  const hojaTallas = SpreadsheetApp.openById("1WTpwX9BWZ7FP0Q-INPv2EXS5O5D9CPimmTElRebnLs4").getSheetByName("Talla");

  const docena = datos.find(fila => fila[0] === 'Docena')?.[1] || 0;
  const unidad = datos.find(fila => fila[0] === 'Unidad')?.[1] || 0;
  const totalDocena = docena + (unidad * 1 / 12);
  const producto = datos.find(fila => fila[0] === 'Producto')?.[1] || '';

  // Si no contiene la palabra "Talla", no iterar
  if (!producto.toLowerCase().includes('talla')) {
    agregarFila(hoja, datos, totalDocena, producto);
    return;
  }

  // Extraer partes del producto
  const match = producto.match(/^(.*Talla)\s*([A-Z0-9]+)\s*(.*)$/i);
  if (!match) {
    SpreadsheetApp.getUi().alert(`El producto "${producto}" no tiene el formato esperado con la palabra "Talla".`);
    return;
  }

  const productoBase = match[1].trim(); // Parte antes de "Talla"
  const tallaActual = match[2].toUpperCase(); // Talla actual
  const infoAdicional = match[3].trim(); // Parte después de la talla

  let limiteInicio = hoja.getRange('F3').getValue();
  let limiteFinal = hoja.getRange('H3').getValue();

  // Si la talla es un número, manejamos la lógica de incremento de 2 en 2
  if (!isNaN(tallaActual)) {
    // Convertir los límites a números
    const limiteInicioNum = parseInt(limiteInicio, 10);
    const limiteFinalNum = parseInt(limiteFinal, 10);

    // Asegurarnos de que los límites sean números válidos
    if (isNaN(limiteInicioNum) || isNaN(limiteFinalNum)) {
      SpreadsheetApp.getUi().alert("Los límites proporcionados no son válidos.");
      return;
    }

    // Comprobar si los límites están dentro del rango numérico
    if (limiteInicioNum > limiteFinalNum) {
      SpreadsheetApp.getUi().alert(`Los límites "${limiteInicioNum}" y "${limiteFinalNum}" están fuera de orden.`);
      return;
    }

    // Iterar de 2 en 2
    let tallasIteradas = [];
    for (let tallaNum = limiteInicioNum; tallaNum <= limiteFinalNum; tallaNum += 2) {
      if (tallaNum <= limiteFinalNum) {
        tallasIteradas.push(tallaNum.toString());
      }
    }

    // Reemplazar la talla actual por las tallas iteradas
    tallasIteradas.forEach(talla => {
      const productoConTalla = `${productoBase} ${talla} ${infoAdicional}`.trim();
      agregarFila(hoja, datos, totalDocena, productoConTalla);
    });

    return;
  }

  // Obtener las tallas desde la hoja "Talla"
  const tallas = hojaTallas.getDataRange().getValues();
  let columnaTallas = -1;
  let tallasColumna = [];

  // Buscar el grupo de tallas que contiene la talla actual
  for (let col = 0; col < tallas[0].length; col++) {
    const grupoTallas = tallas.map(fila => fila[col]?.toString().toUpperCase().trim()).filter(Boolean);
    if (grupoTallas.includes(tallaActual)) {
      columnaTallas = col;
      tallasColumna = grupoTallas;
      break;
    }
  }

  if (columnaTallas === -1) {
    SpreadsheetApp.getUi().alert(`La talla "${tallaActual}" no está en ningún grupo de tallas.`);
    return;
  }

  // Validar límites dentro del grupo de tallas
  const indiceInicio = tallasColumna.indexOf(limiteInicio?.toString().toUpperCase());
  const indiceFin = tallasColumna.indexOf(limiteFinal?.toString().toUpperCase());

  // Si los límites no están en el grupo de tallas, alertar al usuario
  if (indiceInicio === -1 || indiceFin === -1) {
    SpreadsheetApp.getUi().alert(
      `Los límites proporcionados "${limiteInicio}" y "${limiteFinal}" no están dentro del grupo de tallas al que pertenece el producto.`
    );
    return;
  }

  if (indiceInicio > indiceFin) {
    SpreadsheetApp.getUi().alert(`Los límites "${limiteInicio}" y "${limiteFinal}" están fuera de orden.`);
    return;
  }

  // Filtrar las tallas dentro de los límites
  const tallasFiltradas = tallasColumna.slice(indiceInicio, indiceFin + 1);

  // Reemplazar la talla actual por las tallas filtradas
  tallasFiltradas.forEach(talla => {
    const productoConTalla = `${productoBase} ${talla} ${infoAdicional}`.trim();
    agregarFila(hoja, datos, totalDocena, productoConTalla);
  });
}

function agregarFila(hoja, datos, totalDocena, productoConTalla) {
  const datosParaTabla = {
    "Fecha Recepcion": datos.find(fila => fila[0] === 'Fecha Recepcion')?.[1] || '',
    "Tipo Movimiento": datos.find(fila => fila[0] === 'Tipo Movimiento')?.[1] || '',
    "Proveedor": datos.find(fila => fila[0] === 'Proveedor')?.[1] || '',
    "Producto": productoConTalla,
    "Docena": totalDocena,
    "Tipo Financiamiento": datos.find(fila => fila[0] === 'Tipo Financiamiento')?.[1] || '',
    "Almacen": datos.find(fila => fila[0] === 'Almacen')?.[1] || ''
  };

  const filaDatos = [
    datosParaTabla["Fecha Recepcion"],
    datosParaTabla["Tipo Movimiento"],
    datosParaTabla["Proveedor"],
    datosParaTabla["Producto"],
    datosParaTabla["Docena"],
    datosParaTabla["Tipo Financiamiento"],
    datosParaTabla["Almacen"]
  ];

  const ultimaFila = hoja.getLastRow() + 1;
  const rangoDestino = hoja.getRange(`A${ultimaFila}:G${ultimaFila}`);
  rangoDestino.setValues([filaDatos]);

  console.log(`Registro agregado en la fila ${ultimaFila}: ${productoConTalla}`);
}




function crear_guia() {
    // Obtiene la hoja "Guias"
    const hojaGuias = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Guias");
  
    // Obtiene el rango desde la fila 21 hasta la última fila con datos en "Guias"
    const lastRow = hojaGuias.getLastRow();
    const datos = hojaGuias.getRange("A21:G" + lastRow).getValues();
  
    // Verifica si se obtuvieron datos
    if (datos.length === 0) {
        console.log("No hay datos en el rango especificado.");
        return;
    }

    // Agrega una columna con la fecha actual a cada fila del arreglo 'datos'
    const fechaActual = new Date();
    const datosConFecha = datos.map(fila => [fechaActual, ...fila]);
  
    // Obtiene la hoja "GuiaAlmacenDetalle"
    const hojaGuiaAlmacenDetalle = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("GuiaAlmacenDetalle");
    
    // Encuentra la primera fila vacía en la columna A en "GuiaAlmacenDetalle"
    const primeraFilaVacia = hojaGuiaAlmacenDetalle.getLastRow() + 1;
    
    // Pega los datos en el rango a partir de la primera fila vacía en "GuiaAlmacenDetalle"
    hojaGuiaAlmacenDetalle.getRange("A" + primeraFilaVacia + ":H" + (primeraFilaVacia + datosConFecha.length - 1)).setValues(datosConFecha);
    limpiar();
}

function limpiar() {
  // Obtiene la hoja activa
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Guias");
  
  // Obtiene el rango desde A21 hasta la última fila y columna con datos
  const ultimaFila = hoja.getLastRow();
  const ultimaColumna = hoja.getLastColumn();
  
  // Define el rango a limpiar desde A21 hasta el final de la hoja
  const rangoALimpiar = hoja.getRange(21, 1, ultimaFila - 20, ultimaColumna);
  
  // Borra el contenido del rango especificado
  rangoALimpiar.clearContent();

  console.log("Se ha limpiado la información desde A21 en adelante.");
}