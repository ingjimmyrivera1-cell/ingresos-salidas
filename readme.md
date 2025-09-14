
## Para crear el archivo:

```bash
echo "# Sistema de Gestión de SKUs - Lencimoda

Sistema desarrollado en Google Apps Script para la gestión automatizada de SKUs de productos con tallas numéricas y especiales, integrado con Google Sheets.

## 🚀 Características Principales

### 🔧 Funcionalidades de Gestión de SKUs
- **Generación automática de SKUs** basados en tallas numéricas (incremento de 2 en 2)
- **Manejo de tallas especiales** (S, M, L, XL, etc.) según tablas predefinidas
- **Validación inteligente** de datos y formatos
- **Sincronización automática** entre hojas de cálculo

### 📊 Gestión de Productos
- **Extracción automática** de información de productos
- **Validación de datos obligatorios** (Proveedor, Producto, Precio)
- **Manejo de precios** por docena y conversiones
- **Detección de duplicados** al transferir SKUs

## 🏗️ Estructura del Proyecto

\`\`\`
ingresos-salidas/
├── .clasp.json          # Configuración de Clasp
├── .gitignore          # Archivos ignorados por Git
├── appsscript.json     # Configuración de Apps Script
├── Code.js             # Función principal agregar_sku()
├── Producto.js         # Gestión de productos
├── SKU.js              # Funciones de SKUs
├── Guiaalmacen.js      # Guías de almacén
└── README.md           # Documentación
\`\`\`

## ⚙️ Configuración

### Constantes Principales
\`\`\`javascript
const CONFIG = {
  ID_HOJA: '1WTpwX9BWZ7FP0Q-INPv2EXS5O5D9CPimmTElRebnLs4',
  HOJA_ORIGEN: 'SKU',
  HOJA_TALLAS: 'Talla',
  RANGO_DATOS: 'A2:B6',
  CELDA_MINIMO: 'E3',
  CELDA_MAXIMO: 'G3'
};
\`\`\`

### 📋 Flujo de Trabajo

1. **Lectura de Datos**: Obtiene información de proveedor, producto y precio desde \`A2:B6\`
2. **Validación**: Verifica datos obligatorios y formato numérico del precio
3. **Gestión de Tallas**:
   - **Caso 1**: Límites iguales → Una sola iteración
   - **Caso 2**: Tallas numéricas → Iteración de 2 en 2 (6, 8, 10...)
   - **Caso 3**: Tallas especiales → Iteración según tabla predefinida
4. **Escritura**: Inserta los SKUs generados en la hoja destino

## 🛠️ Instalación y Uso

### Prerrequisitos
\`\`\`bash
npm install -g @google/clasp@2.4.2
\`\`\`

### Configuración Inicial
\`\`\`bash
# Login con Google
clasp login

# Clonar proyecto existente
clasp clone <SCRIPT_ID>

# Subir cambios
clasp push
\`\`\`

### Funciones Disponibles

#### \`agregar_sku()\`
Función principal que genera SKUs basados en tallas:
- Lee datos desde \`A2:B6\`
- Valida información obligatoria
- Genera iteraciones según tallas especificadas en \`E3\` y \`G3\`
- Maneja errores con alertas descriptivas

#### \`crear_sku()\`
Transfiere SKUs desde hoja origen a destino:
- Filtra productos duplicados
- Mantiene integridad de datos
- Limpia hoja origen después de transferir

#### \`limpiar_sku()\`
Limpia datos procesados desde la fila 13 hacia abajo

## 📝 Formatos Soportados

### ✅ Tallas Numéricas
- **Entrada**: \`6\` a \`10\`
- **Salida**: \`Talla 6\`, \`Talla 8\`, \`Talla 10\`

### ✅ Tallas Especiales
- **Entrada**: \`S\` a \`L\`
- **Salida**: \`Talla S\`, \`Talla M\`, \`Talla L\` (según tabla)

### ✅ Productos con Texto Adicional
- **Entrada**: \`Boxer Rx Niño Talla 6 Color Negro\`
- **Salida**: \`Boxer Rx Niño Talla 8 Color Negro\`

## 🚨 Manejo de Errores

El sistema incluye validaciones para:
- ✅ Datos obligatorios faltantes
- ✅ Formatos numéricos incorrectos
- ✅ Límites inválidos o fuera de orden
- ✅ Productos sin palabra \"Talla\"
- ✅ Grupos de tallas inconsistentes

## 📊 Estructura de Datos

### Hoja \"SKU\" (Origen)
| Campo                | Posición   |
|----------------------|------------|
| Proveedor            | A2         |
| Producto             | B2         |
| Precio Docena Costo  | B3         |
| Límite Mínimo        | E3         |
| Límite Máximo        | G3         |

### Hoja \"Talla\" (Referencia)
Contiene tablas de tallas organizadas por columnas:
- Kids 1, Kids 2, Adulto 1, etc.

## 🔄 Flujo de Datos

\`\`\`
[Input A2:B6] → [Validación] → [Generación SKUs] → [Output en Columna A-C]
\`\`\`

## 📞 Soporte

**Desarrollador**: Jimmy Rivera  
**Email**: ingjimmyrivera1-cell  
**Repositorio**: [github.com/ingjimmyrivera1-cell/ingresos-salidas](https://github.com/ingjimmyrivera1-cell/ingresos-salidas)

## 📄 Licencia

Este proyecto es de uso interno para **Lencimoda S.A.C.** - Sistema de gestión comercial.

---

**Versión**: 1.0.0  
**Última actualización**: $(date +%d/%m/%Y)" > README.md