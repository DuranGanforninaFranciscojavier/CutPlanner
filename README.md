# CutPlanner v4.1 — Backend Unificado para AppSheet + Taller

Motor de cálculo de despieces, optimización de cortes 1D, gestión de inventario y **compilador de órdenes de trabajo** para carpintería de aluminio/PVC (**Serie GP60**), operando sobre la base de datos **`Trabajos e Inventario`** y consumido desde **AppSheet**.

## Arquitectura (AppSheet "fino" / Backend "grueso")

Toda la lógica de negocio, condiciones y orden de producción viven en **Google Apps Script + Google Sheets** (100% por nombre de cabecera en Fila 1):

* **`Config.gs`**: Tablas, cabeceras, enumeraciones de dominio y catálogo `TODOS_PERFILES` (prefijos únicos `MLGI`/`MLGD`, claves de stock mínimo y límites de zona muerta por perfil).
* **`SheetDB.gs`**: Capa genérica de lectura/escritura por cabeceras (`getHeaderMap`, `readTable`, `appendObjects`, `updateRowByRowNum`, `replaceTableRows`).
* **`Calculos.gs`**: Motor puro de fórmulas GP-60 (**Opción B**: cero fórmulas arrastradas en Google Sheets).
* **`Reader.gs`**: Lectura de `Configuración`, `Trabajos`, `Corredera_GP-60`, `Inventario`, `Plantilla_Tareas` y `Guias_Tecnicas`.
* **`Optimizer.gs`**: Motor 1D (`findSolution_v31`) mediante *Beam Search* + paciencia dinámica + coste progresivo.
* **`InventoryManager.gs`**: Descuento atómico por `ID_Material`, limpieza de restos agotados, alta de retales/almacenables con etiquetas únicas y comprobación de stock mínimo.
* **`PlanWriter.gs`**: Escritura relacional en `Plan_Barras` y `Plan_Cortes_Detalle`.
* **`TaskCompiler.gs`**: Compila ventanas + barras/cortes + `Plantilla_Tareas` + `Guias_Tecnicas` en una jerarquía de 2 niveles para el operario:
  * **`Bloques_Taller`**: agrupadores ejecutables (`OPERATIVO`: barra, lote de máquina o ventana) y paradas obligatorias de revisión (`CONTROL_CALIDAD`).
  * **`Tareas_Taller`**: pasos atómicos con medidas resueltas, resumen breve y enlace opcional `ID_Guia`.
* **`Workflow.gs`**: Transiciones de `Estado_Ventana` por cabecera.
* **`Main.gs`**: Puntos de entrada *headless* para **AppSheet Automation Bots** con `LockService`.

## Tablas en `Trabajos e Inventario`

| Pestaña | Clave Primaria | Función |
| :--- | :--- | :--- |
| `Configuración` | `Clave` | Parámetros globales y stocks mínimos |
| `Trabajos` | `ID_Trabajo` | Cabecera de orden de taller + `ID_Aviso` (enlace futuro a módulo de clientes) + trigger `Accion_Bot` |
| `Corredera_GP-60` | `Id_Ventana` | Ventanas y despieces en valores puros (`Ref` → `ID_Trabajo`) |
| `Bloques_Taller` | `ID_Bloque` | Bloques ejecutables (`OPERATIVO`) y revisiones de fase (`CONTROL_CALIDAD`) |
| `Tareas_Taller` | `ID_Tarea` | Pasos atómicos ordenados (`Ref` → `ID_Bloque`, `ID_Guia`) |
| `Plan_Barras` | `ID_Barra_Plan` | Barras asignadas + campos `ID_Material_Real` / `Nota_Material` para excepciones |
| `Plan_Cortes_Detalle` | `ID_Corte` | Cortes individuales ligados a barra y ventana |
| `Plantilla_Tareas` | `ID_Plantilla` | Receta editable de fabricación por serie (`GP60`) |
| `Guias_Tecnicas` | `ID_Guia` | Fichas de ayuda técnica (resumen corto + detalle completo) |
| `Guias_Imagenes` | `ID_Imagen` | Galería 1-a-N de fotos por guía (`Ref` → `ID_Guia`) |
| `Inventario` | `ID_Material` | Stock de barras nuevas, retales y almacenables |

## Puntos de entrada para AppSheet Bots (`Call a script`)

* **`compilarTrabajo(idTrabajo)`** *(Bot principal)*: ejecuta todo el ciclo de una sola vez cuando `Trabajos[Accion_Bot] = "COMPILAR"` (recalcula ventanas → optimiza cortes e inventario → compila `Bloques_Taller` y `Tareas_Taller` → marca ventanas `Planificada` y trabajo `En_Taller`).
* **`recalcularVentana(idVentana)`**: recalcula una ventana concreta al guardarla.
* **`recalcularProyecto(nombreProyecto, soloPendientes)`**: recalcula en bloque.
* **`optimizarProyecto(nombreProyecto, modo, generarTareas)`**: ejecución directa sin fila previa en `Trabajos`.
