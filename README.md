# CL_UG_UGE_ASR — Ajuste de Salida y Revalorización

AddOn de SAP Business One (.NET Framework 4.7.2) que automatiza el flujo de control de calidad en órdenes de fabricación: calcula ajustes de materia prima por lote y porcentaje de pureza, genera la Salida de Mercancía, cierra la Orden de Producción, crea la Revalorización de Inventario y registra los asientos contables de ajuste y reclasificación.

---

## Requisitos

| Componente | Versión |
|---|---|
| SAP Business One | 10.0 |
| .NET Framework | 4.7.2 |
| Visual Studio | 2022 (toolset 17) |
| log4net | 2.0.12 |

---

## Estructura del proyecto

```
CL_UG_UGE_ASR/
├── Controller/
│   ├── ControllerOWOR.cs     — Flujo de muestreo y cálculo de pureza (OWOR)
│   ├── ControllerOIGN.cs     — Flujo de calidad al guardar recibo de producción (OIGN)
│   └── ControllerOIGE.cs     — Asiento de ajuste al guardar emisión de producción (OIGE)
├── Events/
│   ├── _AppEvent.cs          — Eventos de ciclo de vida de la aplicación
│   ├── _FormDataEvent.cs     — Despacho de eventos de datos de formulario
│   ├── _ItemEvent.cs         — Despacho de eventos de items y botones
│   ├── FormDataEvent/
│   │   ├── DataEventOWOR.cs  — Intercepta guardado/actualización en OWOR
│   │   ├── DataEventOIGN.cs  — Intercepta guardado en OIGN
│   │   └── DataEventOIGE.cs  — Intercepta guardado en OIGE
│   └── ItemEvent/
│       ├── ItemEventOWOR.cs  — Intercepta clics y carga de formulario OWOR
│       ├── ItemEventOIGN.cs  — Intercepta clics y carga de formulario OIGN
│       └── ItemEventOIGE.cs  — Intercepta clics y carga de formulario OIGE
├── Models/
│   ├── ArticuloLineaOF.cs    — DTO de artículos en líneas de orden de fabricación
│   ├── Lote.cs               — DTO de lotes (código y cantidad)
│   └── EmisionDoc.cs         — Estado compartido entre OWOR → OIGN → OIGE
├── Utilities/
│   └── Utilidades.cs         — Conversión numérica, serialización de matrices, COM, asientos
├── Resource/
│   ├── Consultas.settings    — Consultas SQL parametrizadas
│   ├── UISettings.settings   — IDs de formularios, columnas y campos UDF
│   ├── UserFields.xml        — Definición de campos de usuario SAP B1
│   └── UserTables.xml        — Definición de tablas de usuario SAP B1
├── SAPInit.cs                — Punto de inicio: conexión SAP, filtros de eventos
├── SAPMain.cs                — Referencias globales a SBO_Application y oCompany
└── Program.cs                — Entry point de la aplicación Windows
```

---

## Flujos principales

### Flujo 1 — Cálculo de pureza en Orden de Fabricación (OWOR)

**Disparador:** clic en el botón "Calculo Pureza" en el formulario OWOR (FormType 65211).

**Condición de entrada:** el formulario debe estar en modo Agregar o Actualizar.

**Proceso (`ControllerOWOR.CalcularPurezaOrdenDeFabricacion`):**

1. Recorre las líneas de la matriz WOR1.
2. Por cada artículo del grupo 101 (Materia Prima conversante y activa):
   - Lee el lote y la cantidad requerida de la línea.
   - Consulta `ObtenerLotesVencimiento_Lote` para obtener cantidad disponible y % de pureza del lote.
   - Calcula:
     ```
     cntLotePureza  = CantidadDisponible × (Pureza / 100)
     cntCalculada   = cantidadRequerida ≤ cntLotePureza
                        ? (cantidadRequerida × 100) / Pureza
                        : (cntLotePureza × 100) / Pureza
     cntPendiente   = cantidadRequerida > cntLotePureza
                        ? cantidadRequerida − cntLotePureza
                        : 0
     ```
   - Actualiza los UDFs de la línea: `U_URG_CntTeorica`, `U_URG_Pureza`, `U_URG_CantidadLote`, `U_URG_CntLotePureza`, `U_URG_Cantidad`, `U_URG_Pendiente`.
   - Actualiza la columna estándar de cantidad requerida con `cntCalculada`.
   - Si existe cantidad pendiente, busca el siguiente lote disponible (excluyendo ya usados) y agrega una nueva línea en la matriz con el lote siguiente, repitiendo el cálculo hasta cubrir la cantidad o agotar lotes (máximo 10 intentos).

---

### Flujo 2 — Muestreo al actualizar Orden de Fabricación (OWOR)

**Disparador:** actualización de la OWOR cuando el estado cambia a Liberado (`"R"`) y la bandera `U_URG_MuestreoAplicado` está en `"N"`.

**Proceso (`ControllerOWOR.CrearDocumentosMuestreo`):**

1. Obtiene el artículo padre de la orden de producción.
2. Lee el UDF `U_URG_ArtMuestra` del artículo padre para identificar el artículo de muestra. Si está vacío, termina sin error.
3. Busca el artículo de muestra en las líneas de la matriz WOR1.
4. Si se encuentra:
   - Consulta el almacén de calidad EM y el almacén de costo promedio CP.
   - Consulta la determinación de cuentas del artículo padre en el almacén CP.
   - Valida que el costo promedio sea mayor a cero.
   - Crea una **Entrada de Mercancía** con el artículo de muestra, la cantidad y el costo del almacén CP.
   - Actualiza `U_URG_MuestreoAplicado = "Y"` en la OWOR.
   - Vincula la Entrada de Mercancía como documento referenciado en la OWOR.

---

### Flujo 3 — Calidad al guardar Recibo de Producción (OIGN)

**Disparador:** evento `et_FORM_DATA_ADD` (guardado exitoso) en el formulario OIGN (FormType 65214).

**Condición de entrada:** la serie del documento debe tener `U_URG_DocCalidad = "Y"`.

**Proceso (`ControllerOIGN.CrearDocumentosUI`):**

1. Valida la serie de numeración del OIGN.
2. Lee el artículo, cantidad, almacén y precio de la primera línea del DBDataSource.
3. Valida que el artículo pertenezca al grupo "MATERIA PRIMA", "MATERIAL ENVASE" o "MATERIAL EMPAQUE".
4. Consulta la determinación de cuentas (`CntasArticuloIGN1`): cuenta de existencias, cuenta balance, grupo, SN sociedad.
5. Consulta las series de calidad para Salida de Mercancía y Revalorización de Inventario (`SeriesCalidad`).
6. Consulta el almacén de costo promedio CP (`AlmacenEM`).
7. Consulta los lotes asociados al OIGN (`ConsultarLotesRP`).
8. Verifica el flag `U_URG_CldSalida` en la OWOR para evitar doble ejecución.
9. Dentro de una **transacción SAP**:
   - Crea la **Salida de Mercancía** con la cantidad planificada de la OP.
   - **Cierra la Orden de Producción** con la fecha contable del OIGN.
   - Consulta el `DocTotal` de la OIGE asociada a la OP.
   - Crea la **Revalorización de Inventario** con la fórmula:
     ```
     nuevoCosto = ((avgPriceCP × cantidadRP) + docTotalOIGE) / cantidadOP
     ```
   - Crea el **Asiento de Ajuste** basado en el OIGN (tipo "59").
   - Crea el **Asiento de Reclasificación** basado en la OWOR (tipo "202").
   - Actualiza `U_URG_CldSalida = "Y"` en la OWOR.
   - Vincula SM, Revalorización, asiento OIGN y asiento OWOR como documentos referenciados en la OWOR.
10. En caso de error: hace rollback completo de la transacción.

**Reintento:** botón "Reintentar Calidad" (`btnRnIGN`) disponible en el formulario OIGN. Vuelve a ejecutar el flujo desde el punto 1.

---

### Flujo 4 — Asiento de ajuste al guardar Emisión de Producción (OIGE)

**Disparador:** evento `et_FORM_DATA_ADD` (guardado exitoso) en el formulario OIGE (FormType 65213).

**Condición de entrada:** la serie del documento debe tener `U_URG_DocCalidad = "Y"`.

**Proceso (`ControllerOIGE.GenerarAjuste`):**

1. Valida la serie de numeración del OIGE.
2. Consulta la OWOR asociada a la OIGE.
3. Verifica el flag `U_URG_CldAsiento` en la OIGE para evitar doble ejecución.
4. Si `EmisionDoc` no tiene artículo o fecha (escenario de reintento), los repobla desde la OWOR.
5. Si `EmisionDoc.Tercero` está vacío, invoca `CargarDeterminacionCuentasArticulo` para obtenerlo. Si la consulta no retorna Tercero, lanza excepción antes de iniciar la transacción.
6. Dentro de una **transacción SAP**:
   - Crea el **Asiento de Ajuste** basado en la OIGE (tipo "60").
   - Actualiza `U_URG_CldAsiento = "Y"` en la OIGE.
   - Vincula el asiento como documento referenciado en la OWOR.
7. En caso de error: hace rollback solo si la transacción fue iniciada.

**Reintento:** botón "Reintentar Ajuste" (`btnRnIGE`) disponible en el formulario OIGE.

---

## Conversión numérica

SAP B1 retorna valores en dos formatos según la fuente del dato:

| Fuente | Formato | Ejemplo | Tratamiento |
|---|---|---|---|
| `DBDataSource.GetValue()` | InvariantCulture (punto decimal) | `.520000`, `35.000000` | `CultureInfo.InvariantCulture` |
| Matrix XML / EditText UI | es-CO (coma decimal) | `0,52`, `1.350,00` | `CultureInfo("es-CO")` |
| `oRecordset.Fields.Item().Value` | Tipo nativo .NET | `0.52` (boxed double) | `Convert.ToDouble(object)` sin parsing |

La detección es automática en `Utilidades.ConvertSAPStringToDouble`: si el valor contiene coma, usa es-CO; en caso contrario, usa InvariantCulture.

---

## Estado compartido: EmisionDoc

`Models.EmisionDoc` es una clase estática que transporta el contexto entre los tres flujos:

| Campo | Flujo que lo escribe | Flujo que lo consume |
|---|---|---|
| `codigoArticulo` | OWOR (muestreo) | OIGE (ajuste) |
| `fecha` | OWOR (muestreo) | OIGE (ajuste) |
| `numeroDoc` | OWOR / OIGN | Entrada de Mercancía, asientos |
| `cntaBalance` | OIGN (determinación cuentas) | Asiento de ajuste |
| `Tercero` | OIGN / OIGE (determinación cuentas) | Entrada de Mercancía, asientos |
| `monto` | OIGE (Entrada de Mercancía) | — |

---

## Configuración requerida en SAP B1

### Tablas de usuario (UDTs)

| Tabla | Descripción |
|---|---|
| `@URG_ALMACENES_CLD` | Almacenes por grupo de artículo para el proceso de calidad |
| `@URG_ARTMUESTRA_CLD` | Artículos de muestra y cuenta de ajuste |

### Campos de usuario (UDFs)

**NNM1 — Series de documentos**

| Campo | Tipo | Valores |
|---|---|---|
| `U_URG_DocCalidad` | Alpha (1) | `Y` = serie habilitada para calidad |

**OWOR — Órdenes de Fabricación**

| Campo | Tipo | Descripción |
|---|---|---|
| `U_URG_CldSalida` | Alpha (1) | `Y` = proceso de calidad (OIGN) ya ejecutado |
| `U_URG_CldAsiento` | Alpha (1) | `Y` = asiento de ajuste (OIGE) ya creado |
| `U_URG_MuestreoAplicado` | Alpha (1) | `Y` = muestreo ya ejecutado |
| `U_URG_Lote` | Alpha (20) | Número de lote principal |

**WOR1 — Líneas de Orden de Fabricación**

| Campo | Tipo | Descripción |
|---|---|---|
| `U_URG_CntTeorica` | Alpha | Cantidad teórica original antes del ajuste por pureza |
| `U_URG_LineaAutomatico` | Alpha (1) | `Y` = línea procesada automáticamente |
| `U_URG_Pureza` | Float (2 dec.) | Porcentaje de pureza del lote |
| `U_URG_CantidadLote` | Float (6 dec.) | Cantidad disponible en el lote |
| `U_URG_CntLotePureza` | Float (2 dec.) | Cantidad lote × pureza |
| `U_URG_Cantidad` | Float (6 dec.) | Cantidad calculada para SAP |
| `U_URG_Pendiente` | Float (4 dec.) | Cantidad pendiente de cubrir |

**OITM — Artículos**

| Campo | Tipo | Descripción |
|---|---|---|
| `U_URG_ArtMuestra` | Alpha (20) | Código del artículo de muestra vinculado |

---

## Logs

El AddOn genera un archivo de log diario en `%PERSONAL%\Logs\` con el formato:

```
CL_UG_UGE_ASR_YYYYMMDD ; <Empresa SAP> ; <Usuario SAP>.txt
```

Tamaño máximo por archivo: 10 MB con hasta 5 rotaciones.

---

## Requisitos previos en SAP B1

Los siguientes objetos deben existir en la base de datos SAP B1 antes de desplegar el AddOn. El archivo `Resource/UserFields.xml` y `Resource/UserTables.xml` incluidos en el proyecto contienen la definición de los objetos marcados con (\*); el resto debe crearse manualmente desde _Herramientas → Campos definidos por el usuario_ o _Tablas definidas por el usuario_.

---

### Tablas de usuario

| Tabla | Descripción | Tipo |
|---|---|---|
| `@URG_ALMACENES_CLD` (\*) | Almacenes y series por grupo de artículo para el proceso de calidad | `bott_NoObject` |
| `@URG_ARTMUESTRA_CLD` | Artículos de muestra y cuenta de ajuste por configuración | `bott_NoObject` |

**Contenido requerido en `@URG_ALMACENES_CLD`:**

Por cada grupo de artículo que participe en el proceso de calidad se deben registrar exactamente dos filas: la primera para la Salida de Mercancía y la segunda para la Revalorización de Inventario. El AddOn lee ambas filas en ese orden.

| Campo | Descripción | Ejemplo |
|---|---|---|
| `Code` | Código del registro | `001` |
| `Name` | Descripción | `Calidad MP` |
| `Series` | Número interno de la serie SAP (SM en fila 1, RI en fila 2) | `5` |
| `Almacen` | Código del almacén (SM en fila 1, RI en fila 2) | `ALM-CLD` |
| `AlmacenCP` | Código del almacén de costo promedio | `ALM-CP` |
| `U_URG_AlmCldSM` (\*) | Almacén destino de la Salida de Mercancía | `ALM-SM` |

**Contenido requerido en `@URG_ARTMUESTRA_CLD`:**

| Campo | Descripción |
|---|---|
| `Code` | Código del artículo de muestra |
| `U_URG_CntaAjsute` | Cuenta contable de ajuste asociada al artículo |

---

### Campos de usuario (UDFs)

**NNM1 — Series de documentos** (\*)

| Campo | Tabla | Tipo | Tamaño | Valores |
|---|---|---|---|---|
| `U_URG_DocCalidad` | NNM1 | Alpha | 1 | `Y` / `N` |

**OWOR — Órdenes de Fabricación**

| Campo | Tabla | Tipo | Tamaño | Descripción |
|---|---|---|---|---|
| `U_URG_MuestreoAplicado` | OWOR | Alpha | 1 | `Y` cuando el muestreo fue ejecutado |
| `U_URG_CldSalida` | OWOR | Alpha | 1 | `Y` cuando el flujo de calidad (OIGN) fue ejecutado |

**OIGE — Emisión de Producción**

| Campo | Tabla | Tipo | Tamaño | Descripción |
|---|---|---|---|---|
| `U_URG_CldAsiento` | OIGE | Alpha | 1 | `Y` cuando el asiento de ajuste fue creado |

**WOR1 — Líneas de Orden de Fabricación**

| Campo | Tabla | Tipo | Decimales | Descripción |
|---|---|---|---|---|
| `U_URG_Lote` | WOR1 | Alpha (20) | — | Número de lote seleccionado |
| `U_URG_LineaAutomatico` | WOR1 | Alpha (1) | — | `Y` = línea procesada / `N` = pendiente de calcular |
| `U_URG_CntTeorica` | WOR1 | Alpha | — | Cantidad teórica original antes del ajuste |
| `U_URG_Pureza` | WOR1 | Float | 2 | Porcentaje de pureza del lote |
| `U_URG_CantidadLote` | WOR1 | Float | 6 | Cantidad disponible en el lote |
| `U_URG_CntLotePureza` | WOR1 | Float | 2 | Cantidad lote × pureza |
| `U_URG_Cantidad` | WOR1 | Float | 6 | Cantidad calculada a usar en SAP |
| `U_URG_Pendiente` | WOR1 | Float | 4 | Cantidad pendiente de cubrir con otro lote |

**OITM — Artículos**

| Campo | Tabla | Tipo | Tamaño | Descripción |
|---|---|---|---|---|
| `U_URG_ArtMuestra` | OITM | Alpha | 20 | Código del artículo de muestra vinculado al artículo padre |

---

### Series de documentos

Las series deben crearse desde _Gestión → Definiciones → Finanzas → Series de numeración de documentos_ y configurarse con el campo `U_URG_DocCalidad = 'Y'` para que el AddOn las reconozca como series de calidad.

| Documento | Uso | Campo requerido |
|---|---|---|
| Recibo de Producción (OIGN) | Serie que activa el flujo completo de calidad | `U_URG_DocCalidad = 'Y'` |
| Emisión de Producción (OIGE) | Serie que activa la generación del asiento de ajuste | `U_URG_DocCalidad = 'Y'` |
| Salida de Mercancía | Serie utilizada para crear la SM automática en el flujo OIGN | Registrar su número interno en `@URG_ALMACENES_CLD` (fila 1) |
| Revalorización de Inventario | Serie utilizada para crear la RI automática en el flujo OIGN | Registrar su número interno en `@URG_ALMACENES_CLD` (fila 2) |

---

### Búsquedas formateadas

| Campo | Objeto | Propósito |
|---|---|---|
| `U_URG_Lote` (WOR1) | Matriz de líneas OWOR | Permitir al usuario seleccionar el lote disponible por artículo y almacén. La consulta debe filtrar sobre `OBTN`/`OBTQ` por artículo, almacén y fecha de vencimiento. |
| `U_URG_ArtMuestra` (OITM) | Ficha de artículo | Vincula el artículo padre con su artículo de muestra registrado en `@URG_ARTMUESTRA_CLD`. |

---

## Mejoras pendientes de implementación

### Cache de consultas SQL en CalcularPurezaOrdenDeFabricacion

**Ubicación:** `Controller/ControllerOWOR.cs` — método `CalcularPurezaOrdenDeFabricacion`, línea ~431.

**Problema:** se ejecuta una consulta `EsConversanteOActivo` individual por cada fila de la matriz. En una matriz de 68 filas esto genera 68 roundtrips a base de datos (~650 ms).

**Solución propuesta:** ejecutar una sola consulta antes del loop y guardar los resultados en un `HashSet<string>` para búsqueda en memoria O(1).

### Cache de llamadas GetByKey en CalcularPurezaOrdenDeFabricacion

**Ubicación:** `Controller/ControllerOWOR.cs` — método `CalcularPurezaOrdenDeFabricacion`, línea ~425.

**Problema:** se llama a `oItems.GetByKey(articuloLineas)` una vez por fila (~340 ms en 68 filas). Esta lectura puede combinarse con la consulta del punto anterior.

**Solución propuesta:** reemplazar por un `Dictionary<string, int>` (ItemCode → ItemsGroupCode) precargado antes del loop.

### Scope de la variable `automatico`

**Ubicación:** `Controller/ControllerOWOR.cs` — método `CalcularPurezaOrdenDeFabricacion`, línea ~392.

**Problema:** la variable `automatico` está declarada fuera del loop cuando su uso es local a cada iteración.

**Solución propuesta:** mover la declaración al interior del bloque `if` donde se asigna.
