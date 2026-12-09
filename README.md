# CutPlanner v4 — Backend Headless para AppSheet + Google Sheets

Motor de cálculo de despieces, optimización de cortes 1D y gestión de inventario para carpintería de aluminio/PVC (**Serie GP60**), diseñado como backend sobre la hoja de cálculo **`Trabajos e Inventario`** y consumido desde **AppSheet**.

## Arquitectura

Sin lógica visual ni dependencias de formato en hojas: todas las tablas se leen y escriben exclusivamente por **nombre de cabecera (Fila 1)**.

* **`Config.gs`**: Nombres de hojas, constantes de cabeceras, enumeraciones de estado y catálogo `TODOS_PERFILES` (con códigos de etiqueta únicos, claves de stock mínimo y soporte de zona muerta por perfil).
* **`SheetDB.gs`**: Capa genérica de lectura/escritura por cabeceras (`getHeaderMap`, `readTable`, `appendObjects`, `updateRowByRowNum`, `replaceTableRows`).
* **`Calculos.gs`**: Motor puro de fórmulas de despiece GP-60 (**Opción B**: cero fórmulas en celdas de Google Sheets). Calcula `Ancho_Corte`, `Alto_Corte`, perfiles (`2 Hojas` y `Compacto`), cristales y `Medio_Hoja_Lateral`.
* **`Reader.gs`**: Lectura de `Configuración`, `Inventario` y ventanas pendientes de `Corredera_GP-60`.
* **`Optimizer.gs`**: Motor de optimización 1D (`findSolution_v31`) mediante *Beam Search* con paciencia dinámica y modelo de puntuación progresivo (*Menos es Más*).
* **`InventoryManager.gs`**: Descuento transaccional de stock por `ID_Material`, compactación de restos agotados, alta de retales/almacenables con prefijos únicos (`MLGI`/`MLGD` diferenciados) y control de stock mínimo.
* **`PlanWriter.gs`**: Escritura relacional en `Plan_Barras` (1 fila = 1 barra) y `Plan_Cortes_Detalle` (1 fila = 1 corte individual).
* **`Workflow.gs`**: Transiciones de `Estado_Ventana` por cabecera (`Pendiente` → `Planificada` → `Cortada` → `Finalizada`).
* **`Main.gs`**: Puntos de entrada *headless* para **AppSheet Automation Bots** (`Call a script`) con `LockService` + envoltorio de menú opcional para escritorio.

## Tablas en `Trabajos e Inventario`

| Pestaña | Función | Clave Primaria |
| :--- | :--- | :--- |
| `Configuración` | Parámetros globales y stocks mínimos | `Clave` |
| `Corredera_GP-60` | Ventanas y despieces calculados (valores puros) | `Id_Ventana` |
| `Plan_Barras` | Barras físicas o virtuales asignadas por lote | `ID_Barra_Plan` |
| `Plan_Cortes_Detalle` | Cortes individuales listos para agrupar y marcar en AppSheet | `ID_Corte` |
| `Inventario` | Stock de barras nuevas, retales y almacenables | `ID_Material` |

## Puntos de entrada para AppSheet Bots

* **`recalcularVentana(idVentana)`**: Recalcula y persiste el despiece de una ventana concreta al crear/editar desde AppSheet.
* **`recalcularProyecto(nombreProyecto, soloPendientes)`**: Recalcula en bloque las ventanas de un proyecto.
* **`optimizarProyecto(nombreProyecto, modo)`**: Ejecuta la optimización en modo `'MODO_SOLO'` o `'PRODUCCION'`, escribe `Plan_Barras` y `Plan_Cortes_Detalle`, actualiza `Inventario` (en producción), marca las ventanas como `'Planificada'` y devuelve un resumen JSON estructurado.
