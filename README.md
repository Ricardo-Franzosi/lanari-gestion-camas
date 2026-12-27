# Gestión de camas · Instituto Lanari

Panel web de **consulta** del estado de camas e internaciones del Instituto Lanari (IDIM-UBA). Muestra:

- **Mapa de camas:** 1º piso con UBE, 2º piso, UTI y Guardia, con un indicador de camas libres por sector. Compara la ocupación contra la matriz de 58 camas y marca aislamiento y pases. En el 2º piso, D1–D2 (Hemodinamia) y D5–D6 (Trasplante) se muestran como **reservadas** cuando están desocupadas y no cuentan como libres; D3–D4 son Internación general.
- **Gestión de camas** (menú desplegable; datos del Sector de Gestión de Camas, responsable Paula Appugliese):
  - **Solicitud de internación** (primera opción): enlace a la consulta de cápita PAMI, QR del formulario digital, procedimiento operativo y Resolución RSFC-2026-678-E-UBA-DIREC#LANARI.
  - **Movimientos y agenda:** altas, pases, camas esperando, agenda semanal, próximos ingresos y traslados pendientes.
  - **Espera y suspensiones:** ingresos de los próximos 14 días, OP pendientes, reprogramaciones y suspensiones por falta de cama.
  - **Indicadores:** pedidos por mes, Sala/UTI, cápita/extracápita y calidad del registro.
- **Rechazos guardia:** datos que informan los administrativos de guardia (responsable Lorena Iriarte).
- **Estadísticas:** planillas del Departamento de Estadística recopiladas por Corina Páez: resumen general (2024–2026), **indicadores por servicio** (consultas y variación interanual, participación en el Instituto, % de demanda espontánea, cirugías cada 100 consultas, prácticas por consulta, tendencia de 3 meses y mes pico; ordenables y con detalle de las filas usadas) y vista interactiva por especialidad, con búsqueda de médicos y prácticas.

Las fotos de las responsables de cada área no están en el repositorio: el servidor las envía solo después de iniciar sesión (archivo privado en Drive, `CONFIG.FOTOS_ID`).

> **Este repositorio no contiene datos de pacientes.** La página lee la planilla de Google *“SOLICITUD DE CAMAS PARA INTERNACION”* en el momento de cada consulta, a través de un Google Apps Script, y solo después de verificar el acceso. Nunca subas exports, Excel ni CSV con datos (el `.gitignore` los bloquea).

## Estadísticas (copia automática)

- `actualizarEstadisticas()` en [`apps-script/Code.gs`](apps-script/Code.gs) corre **todos los días a las 6:00** (se instala con `instalarEstadisticas()`).
- Lee **solo** las carpetas “Est. especialidad 2024 / 2025 / 2026” de Corina Páez y la planilla general 2024; convierte cada Excel y guarda los valores como texto en la hoja privada “Panel camas Lanari - estadísticas (copia automática)”.
- Si un mismo archivo está en varias carpetas, usa el más reciente. En el panel, para cada especialidad y año se muestra la planilla más reciente que tenga ese año.
- Antes de guardar, **descarta las filas con texto en las columnas de datos** (listados nominales de pacientes, como los de Neurocirugía), para que no lleguen al panel.
- Las hojas de valorización en pesos se descartan en el panel.

## Rechazos desde la guardia (carga automática)

- La tabla vive en la hoja **“Rechazos guardia Lanari”**, en la cuenta institucional franzosi.ricardo@lanari.uba.ar, compartida **en modo lectura** con la cuenta que publica el panel.
- El script [`apps-script/Rechazos.gs`](apps-script/Rechazos.gs) corre ahí **todos los días a las 7:00**:
  - lee los mails de `guardia@lanari.uba.ar` que dicen “rechazo” y agrega una fila por rechazo;
  - aplica las anulaciones marcando el rechazo original como “Anulado” cuando el hilo, identificador o nombre/día permite un vínculo inequívoco; conserva avisos y trazas sin contarlos como rechazos;
  - los avisos y originales ambiguos quedan **“A revisar”** (no computables en los indicadores) y los avisos pendientes se reintentan cada día;
  - para el mismo paciente y día deduplica por DNI, beneficio completo o nombre completo sin contradicción de identificadores. Nunca identifica duplicados solo por apellido.
- Después de actualizar el código institucional, ejecutar `probarLogicaRechazos()` (pruebas sintéticas, sin cambios en Gmail/Sheets). Guardar el script sin reinstalar ni reimportar la base: el disparador existente usa el código guardado.
- No toca la bandeja: no marca como leído ni etiqueta. Los mails procesados quedan registrados en la pestaña PROCESADOS.
- Solo lee el **texto del mail**, no los PDF adjuntos.
- La base histórica (enero a noviembre de 2026) se importó del archivo depurado.

## Facturación PAMI (actualización automática)

Pestaña **Facturación PAMI** (responsable de supervisar los procesos administrativos y la carga de la documentación respaldatoria: Griselda Rios). Tres sub-pestañas:

1. **General**: facturación bruta, débitos y neto 2025–2026 por mes.
2. **Especialidades**: aporte de cada especialidad (agrupa los módulos; p. ej. Hemodinamia = 208 + 209 + 210), ranking por facturación e indicadores (participación, promedio mensual, variación 2026 vs 2025, demora prestación→liquidación, mes pico).
3. **Recuperos**: cada rechazo (conformado o de oficio) con su valor en $ según las OP de recupero de PAMI, prestador, meses de internación; y los recuperos mensuales de laboratorio (módulos 5, 34 y 17).

La pestaña **Rechazos** prioriza los débitos efectivamente registrados en FAC_LIQ por mes de liquidación: recuperos, cargos administrativos y suma de ambos, con el último período publicado. No muestra una tarjeta con importe global listado, ni mezcla esos universos. Una liquidación todavía no publicada se muestra como sin dato, no como cero. Cada rechazo permite desplegar OP únicas (REC_RECH + REC_OPS), ordenadas por última liquidación informada, con períodos, prestador, último descuento comprobable por cohorte y estado de la aplicación individual. La asociación valida identificación y fechas, reúne múltiples episodios sin sobrescribir y señala las OP compartidas. La comparación FAC_MOD de cápita de internación es agregada por cohorte: solo se muestra importe conciliado por cohorte unívoca cuando existe una única OP, ambas categorías coinciden al centavo y no hay OP multi-liquidación ni datos inconsistentes. No equivale a comprobante OP individual. En los demás casos se indica “No individualizado”. El saldo de conciliación de la cohorte se muestra separado (no es saldo individual ni descuento futuro confirmado); el listado por episodio permanece como respaldo desplegable.

Los datos **no están en este repositorio**: viven en la carpeta privada de Drive "Facturación PAMI Lanari (privado)" del dueño del script y se entregan solo con sesión iniciada.

- `actualizarFacturacion()` corre todos los días a las 7:30: importa el archivo `portal_pami_AAAAMM.xlsx` más nuevo de la carpeta (lo deja la verificación mensual del portal PAMI), rearma las facturas desde la planilla "gestion" de Cobranzas y recalcula el cruce rechazo ↔ recupero.
- Instalación (una vez, después de pegar el Code.gs nuevo): en el editor de Apps Script ejecutar `instalarFacturacion()` y autorizar los permisos; luego **Implementar → Gestionar implementaciones → editar → Versión nueva**.

## Facturación a obras sociales

Pestaña **Facturación OS** (responsable del área de Facturación y Presupuestos: Silvana Marano). Desde 01/2025, por obra social (sin PAMI, que tiene su propia pestaña; DOSUBA, la obra social de la UBA, se muestra aparte como acumulado porque no registra pagos): facturado, debitado, cobrado (saldo de las facturas con fecha de pago), deuda (saldo de las facturas sin fecha de pago), antigüedad de la deuda, plazo promedio de cobro y notas de crédito. Fuente: planilla "gestion" de Facturación/Cobranzas; el script la copia cada día a la pestaña privada FAC_OS (dentro de `actualizarFacturacion()`). Las variantes de nombre de una misma obra social se agrupan en el panel por palabras clave (`OS_REGLAS` en index.html).

## Cómo funciona el acceso

1. La persona ingresa su mail **@lanari.uba.ar**.
2. El Apps Script le manda un **código de 6 dígitos** a ese mail. Vence en 10 minutos y admite 5 intentos.
3. Con el código correcto se abre una sesión de **6 horas**. Cada consulta y cada actualización (automática cada 5 minutos) trae el estado actual de la planilla.

Opcional:
- **Pestaña `ACCESO`** en la planilla, con mails en la columna A: si existe, solo entran esos mails del dominio. Si no existe, entra cualquier mail @lanari.uba.ar.
- **Pestaña `LOG ACCESOS`**: si existe, se registra fecha, mail y acción de cada ingreso y consulta.

## Puesta en marcha

### 1. Apps Script (una sola vez)

Lo tiene que hacer alguien con acceso de **edición** a la planilla. Los mails con el código salen desde la cuenta de esa persona.

1. Abrir la planilla → **Extensiones → Apps Script**.
2. Borrar el contenido de `Código.gs` y pegar el de [`apps-script/Code.gs`](apps-script/Code.gs). Guardar.
3. En el selector de funciones elegir **`autorizar`** → **Ejecutar** → aceptar los permisos (leer la planilla y enviar mails).
4. **Implementar → Nueva implementación** → tipo **Aplicación web**:
   - *Descripción:* `panel camas`
   - *Ejecutar como:* **Yo**
   - *Quién tiene acceso:* **Cualquier usuario**
5. **Implementar** y copiar la **URL de la aplicación web** (termina en `/exec`).

> Si después se modifica el script: **Implementar → Gestionar implementaciones → editar (lápiz) → Versión: nueva → Implementar**. Así la URL sigue siendo la misma.

### 2. Configurar la página

Editar [`config.js`](config.js) y pegar la URL:

```js
window.LANARI_CONFIG = {
  APPS_SCRIPT_URL: 'https://script.google.com/macros/s/XXXXXXXX/exec',
  DOMINIO: 'lanari.uba.ar',
};
```

### 3. GitHub Pages

**Settings → Pages → Source: Deploy from a branch → `main` / `(root)` → Save.** El panel queda en `https://ricardo-franzosi.github.io/lanari-gestion-camas/`.

## Sin conexión al servidor

El botón **Cargar export** permite abrir una descarga de la planilla (Archivo → Descargar → Microsoft Excel). El archivo se procesa solo en el navegador y no se sube a ningún lado.

## Seguridad: lo que conviene saber

- La URL del Apps Script es pública, pero sin un código válido no entrega datos. Los códigos y las sesiones se guardan con vencimiento en la caché del script.
- Cualquier persona con un mail @lanari.uba.ar puede pedir acceso, salvo que se use la pestaña `ACCESO`.
- La planilla en Google **no** debe estar compartida como “cualquier persona con el enlace”.
- Cuota de envío de mails de Apps Script: 100 por día con cuenta gratuita y 1500 con Google Workspace.
- La página tiene `noindex` para que no aparezca en buscadores.
