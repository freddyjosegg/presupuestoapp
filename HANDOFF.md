# Handoff de Revisión y Desarrollo — PresupuestoApp

**Fecha:** 2026-12-09  
**Rama:** `fix/audit-and-excel-review` (creada desde `main` sin modificar producción)  
**Instrucción para continuar en otro equipo:** Lee este archivo y ejecuta `npm install` + `node tests/test_bug_fixes.js` + `npm run test:all`.

---

## 1. Cambios ya aplicados y verificados (P0 / P1)

- **`js/main.js`**
  - **Franqueo Postal con peso volumétrico:** si `sumBultosWeight === 0` y `weight > 0` (ej. peso físico `0` y peso volumétrico `> 0`), calcula el 10% sobre el flete base cuando `weight / count <= 30 kg`.
  - **Exclusión mutua `CAR` / `CAR F`:** ambos pueden quedar desactivados, pero al marcar `chkCar` se desmarca `chkCarf` y viceversa.
  - **Limpieza en `clearMatrixPrices()`:** limpia `appState.calculations` y oculta todas las filas condicionales del recibo (`discountRow`, `fleteNetoRow`, `itemTdgRow`, `itemGcdRow`, `itemCarRow`, `itemCarfRow`, `itemSeguroRow`, `itemContenedorRow`, `itemEmbalajeRow`).
  - **Edición manual de Origen/Destino:** al escribir en el input sin elegir un ítem del dropdown, limpia `dataset.value` y llama `onRouteChanged()`.
  - **`showToast()` seguro:** inserta el mensaje usando `textContent` en lugar de interpolar HTML.
- **`sw.js`**
  - `CACHE_NAME` actualizado a `presupuestoapp-v20`.
  - Excluido `url.pathname.startsWith('/api/')` del caché para que `/api/latest-excel` no sirva metadatos viejos.
  - Agregado `.catch()` en `fetch` sin caché para devolver `503 Offline`.
- **`server.js`**
  - Auto-genera `key.pem` y `cert.pem` con `openssl` si faltan en local.
  - `decodeURIComponent` envuelto en `try/catch` (`400` ante URIs malformadas).
  - Validación estricta de path traversal usando `path.sep`.
  - Reutiliza directamente `api/latest-excel.js` (sin lógica duplicada).
- **`tests/test_bug_fixes.js`**
  - Suite de 7 pruebas (SW, servidor sin certs / URI malformada, y 5 E2E en Puppeteer) que reproducen todos los bugs anteriores.

### Estado de pruebas al hacer handoff
- `node tests/test_bug_fixes.js`: **7/7 PASS**
- `npm run test:all` (`test:math`, `test:offline`, `test:excel`, `test:pwa`): **PASS (exit code 0)**

---

## 2. Hallazgos en el Excel DB (`DB/TARIFA ACTUAL PAQUETERIA USD 210526.xlsm`)

1. **`TARIFA CONSIGNADO AGENCIA USD` truncada en 250 kg:**
   - Filas `259..5008` (`Hasta 251` a `Hasta 5000`) **sí tienen tarifas `Y01..Y05`**, pero la **columna B está vacía (`undefined`)**.
   - `js/worker.js` descarta esas **4,750 filas** y la tabla queda hasta `250 kg`, por lo que envíos `> 250 kg` en *Retiro en Agencia* cobran tarifa de `250 kg`.
2. **`TARIFA ENTREGA A DIRECCION USD` — error de tipeo en fila 259:**
   - Fila 259 (`Hasta 251`) tiene columna B = `252` (duplicado con fila 260 `Hasta 252`). Al cotizar `252 kg`, toma el precio de `251 kg` (`$179.96` en `Y01`) en vez de `$180.36`.
3. **`CONSULTA FLETE USD`:**
   - Código `GTE` existe en rutas pero **no** está en los catálogos de Origen ni Destino.
   - 11 duplicados en catálogo de Orígenes y 5 en Destinos.
   - 420 combinaciones Origen × Destino sin ruta (muestran `#N/A`).

---

## 3. Pendientes por resolver / decidir

1. **Decisión de negocio (*Retiro en Agencia* `> 250 kg`):**
   - Confirmar si *Retiro en Agencia* tiene límite real de `250 kg` (bloquear/advertir en UI) **o** si admite hasta `5,000 kg` (leer límite desde `"Hasta N"` en `js/worker.js` y/o corregir columna B del Excel y la fila 259 `251 -> 252`).
2. **P2 — Desduplicar motor matemático en tests:**
   - Extraer `runScenario` y funciones de redondeo a un módulo compartido (ej. `js/calc.js`) para que `tests/test_math_unit.js` pruebe el código real en lugar de una copia. (Recordar actualizar `Caso 2` en `test_math_unit.js` si se alinea con la regla de `CAR` / `CAR F` mutuamente excluyentes.)
