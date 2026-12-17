# App Solicitud Almuerzo

Aplicacion web para gestionar pedidos de almuerzo institucional con Google Apps Script y Vue.js.

## Funcionalidades principales

- Pedidos de almuerzo por fecha con reglas de negocio dinámicas para combinaciones de menu y tipo de selección (única vs múltiple).
- Roles de `USUARIO`, `ADMIN_DEP` y `ADMIN_GEN`.
- Sistema de votaciones y valoraciones:
  - Valoración de comidas diarias (1 a 5 estrellas con comentario, disponible a partir de las 12:00 PM del mismo día o días posteriores).
  - Valoración del proveedor de alimentos activo (1 a 5 estrellas con comentarios, actualizable en el tiempo con historial de auditoría).
  - Panel administrativo de satisfacción con métricas KPI, distribución de estrellas y listado de opiniones.
- Mecanismo homologado de aviso general unificado:
  - Modal con portada/cover gradiente, badge, título, descripción e iconografía.
  - Soporte de múltiples slides/pantallas con navegación interactiva.
  - Control de frecuencia mediante fecha de expiración y límite máximo de cierres persistido en `Usuarios.preferencias_json`.
  - Configuración y publicación directa desde el panel de administración.
- Importación robusta de menú semanal desde Excel/TSV compatible con celdas multilínea entrecomilladas sin desalinear columnas ni generar opciones espurias.
- Gestion de usuarios, departamentos, menu, categorias de menu configurables, dias libres y configuracion del sistema.
- Recordatorios, cierre diario, respaldos en Drive y reportes por correo.
- Pausa global del servicio con aviso configurable, acceso exclusivo de administradores generales y menú vacío para TI.
- Historial durable de cierres, monitor independiente y recuperación de archivos y correos pendientes desde Configuración.
- Avisos por correo cuando se carga menu nuevo, cuando un cambio de menu cancela pedidos afectados y cuando Calendario suspende un almuerzo.
- Reporte diario consolidado con detalle por departamento y Excel general con hojas separadas.
- Resumen del usuario con costo acumulado por almuerzos segun el precio vigente en cada fecha.
- Mini juego "Mini chef" con puntaje mensual, ranking, cooldown diario y sincronizacion de progreso en la hoja `Usuarios`.

## Estructura base

La solucion usa estas hojas en la spreadsheet:

- `Config`
- `Usuarios`
- `Departamentos`
- `Menu`
- `CategoriasMenu`
- `Pedidos`
- `RegistroCierres`
- `DiasLibres`
- `ValoracionesComida`
- `ValoracionesProveedor`
- `HistoricoValoracionesProveedor`

La hoja `CategoriasMenu` almacena las columnas: `id`, `nombre`, `orden`, `estado`, `alias_importacion`, `es_combinable`, `combinable_con`, `tipo_seleccion`.
La hoja `ValoracionesComida` almacena: `id`, `pedido_id`, `fecha_consumo`, `email_usuario`, `nombre_usuario`, `departamento`, `puntuacion`, `comentario`, `platos_resumen`, `timestamp_creacion`, `timestamp_actualizacion`.
La hoja `ValoracionesProveedor` almacena las calificaciones activas del período: `id`, `proveedor_periodo_id`, `proveedor_nombre`, `email_usuario`, `nombre_usuario`, `departamento`, `puntuacion`, `comentario`, `version_voto`, `timestamp_creacion`, `timestamp_actualizacion`.
La hoja `HistoricoValoracionesProveedor` registra el log inmutable de cada emisión o actualización de voto: `id`, `proveedor_periodo_id`, `proveedor_nombre`, `email_usuario`, `nombre_usuario`, `departamento`, `puntuacion`, `comentario`, `timestamp`.

## Setup inicial

1. Abre el editor de Apps Script.
2. Ejecuta `setupSheetsAndConfig()` desde `Setup.js`.
3. Verifica que se hayan creado y actualizado todas las hojas requeridas (`CategoriasMenu`, `ValoracionesComida`, `ValoracionesProveedor`, `HistoricoValoracionesProveedor`).
4. Revisa `Config` y completa los valores operativos necesarios.

Al ejecutar el setup en una instalacion existente se migran automáticamente los encabezados faltantes sin alterar datos existentes.

## Configuracion relevante

Claves importantes en `Config`:

- `HORA_ENVIO` (Hora militar de envío de reporte diario de lunes a jueves)
- `MINUTOS_PREV_CIERRE` (Minutos antes del envío para cerrar pedidos de lunes a jueves, mínimo 30)
- `HORA_ENVIO_VIERNES` (Hora militar de envío de reporte diario los viernes)
- `MINUTOS_PREV_CIERRE_VIERNES` (Minutos antes del envío para cerrar pedidos los viernes, mínimo 30)
- `HORA_RECORDATORIO`
- `ADMIN_EMAILS`
- `RESPONSIBLES_EMAILS_JSON`
- `DAILY_REPORT_MODEL_ID`
- `BACKUP_FOLDER_ID`
- `TEST_EMAIL_MODE`
- `TEST_EMAIL_DEST`
- `MEAL_PRICE_CURRENT`
- `MEAL_PRICE_HISTORY_JSON`
- `MENU_DAY_ENDPOINT_TOKEN`
- `ANNOUNCEMENT_ENABLED`
- `ANNOUNCEMENT_ID`
- `ANNOUNCEMENT_EXPIRES_ON`
- `ANNOUNCEMENT_MAX_DISMISS`
- `ANNOUNCEMENT_PAYLOAD_JSON`
- `PROVIDER_NAME`
- `PROVIDER_PERIOD_ID`
- `PROVIDER_PERIOD_START`

Notas sobre horarios de cierre y reportes:

- v7.39 integra estos horarios junto con la correccion del endpoint de v7.38. Las claves faltantes se crean automaticamente al inicializar la app o guardar Config, preservando los valores existentes; no es necesario ejecutar `setupSheetsAndConfig()` en una instalacion existente. Tras `clasp push`, actualizar el deployment de la Web App conservando la URL. Si los triggers fueron reemplazados por una version anterior, ejecutar `installTriggers()` una vez para reconstruir los horarios configurados.
- `.claspignore` permite el manifest y los archivos de la app, incluidos `Operations.js` y `Reports.js`. Excluye pruebas y herramientas locales.
- El sistema utiliza la mecánica de `HORA_ENVIO` y `MINUTOS_PREV_CIERRE` para determinar dinámicamente cuándo se cierran los pedidos (`cierre = envio - minutos_previos`).
- Permite al administrador configurar horarios y minutos de anticipación diferenciados para días regulares (Lunes a Jueves) y Viernes (`HORA_ENVIO_VIERNES` y `MINUTOS_PREV_CIERRE_VIERNES`).
- **Regla obligatoria de 30 minutos:** Tanto `MINUTOS_PREV_CIERRE` como `MINUTOS_PREV_CIERRE_VIERNES` deben ser un valor entero $\ge 30$. Esta restricción se valida en cliente y servidor, asegurando que los pedidos siempre cierren al menos 30 minutos antes del envío del reporte.
- Los triggers de tiempo (`scheduledDailyClose`) se gestionan automáticamente ejecutando el cierre a `HORA_ENVIO` de lunes a jueves y a `HORA_ENVIO_VIERNES` los viernes.
- En los correos de recordatorio (`scheduledSendReminders`), el mensaje indica dinámicamente la hora límite que corresponde al día de corte en curso y omite enviar recordatorios si los pedidos ya están cerrados.

Notas sobre valoraciones y proveedor:

- Las valoraciones de comida solo están habilitadas para días con pedidos activos. Para el día en curso, se habilitan a partir de las 12:00 PM (hora de almuerzo); para días pasados, están siempre disponibles.
- Las valoraciones de proveedor permiten a los usuarios calificar al proveedor contratado y actualizar su voto en cualquier momento.
- Cuando el Administrador General cambia de proveedor o inicia un nuevo período (`apiResetProviderPeriod`), se actualiza `PROVIDER_PERIOD_ID`, reiniciando los votos activos para el nuevo ciclo y conservando el historial previo.

Notas sobre aviso general:

- Reemplaza y unifica los antiguos banners y popovers dispersos (`PLAN_WEEK_TEXT`, `SUMMARY_COST_HINT`, etc.).
- `ANNOUNCEMENT_PAYLOAD_JSON` almacena la lista de slides (título, badge, descripción, icono, tema).
- El conteo de veces que un usuario ha descartado cada aviso se guarda en su `preferencias_json` bajo `announcements[announcement_id]`.

## Endpoint JSON de menu por fecha

La Web App expone un endpoint de solo lectura para integracion con TI:

`GET {APP_URL}?endpoint=menu-dia&fecha=YYYY-MM-DD&token={MENU_DAY_ENDPOINT_TOKEN}`

Detalles:

- `fecha` tambien puede enviarse como `date`.
- `token` debe coincidir con la clave `MENU_DAY_ENDPOINT_TOKEN` de la hoja `Config`.
- Si `MENU_DAY_ENDPOINT_TOKEN` esta vacio, el endpoint queda deshabilitado.
- La respuesta incluye solo platos habilitados (`habilitado = SI`) de la hoja `Menu`.
- El endpoint devuelve JSON con `ok`, `fecha`, `date`, `label`, `existeMenu`, `exists`, `menu`, `items`, `appVersion` y `generadoEn`.
- Desde v7.38, las claves de `menu` y `items[].categoria` usan el nombre visible de `CategoriasMenu`, incluidas categorias inactivas con platos habilitados. Los identificadores internos se conservan en las hojas; si una categoria no figura en el catalogo, se conserva su valor original para no perder platos.
- La cache del endpoint dura hasta 300 segundos y contempla las revisiones de menu y categorias, por lo que los cambios de nombre realizados desde la app invalidan la respuesta anterior. El catalogo se resuelve una sola vez por respuesta sin cache.
- Para aplicar este ajuste, ejecutar `clasp push` y actualizar el deployment de la Web App que consume TI, conservando su URL. No requiere ejecutar `setupSheetsAndConfig()` ni cambiar Config, scopes o estructura de hojas.

## Reglas operativas de menu

- Las categorias del menu se administran desde `Administracion > Gestion de Menu > Configurar categorias`. Se pueden definir:
  - Nombre visible, orden y estado.
  - Tipo de selección: `UNICA` (un solo plato) o `MULTIPLE` (varios platos, como Caldos).
  - Combinabilidad: si es combinable con otras categorías y lista específica de categorías compatibles (`combinable_con`).
  - Alias de importación alternativos separados por coma.
- El parser de importación semanal procesa de forma segura texto tabulado de Excel (TSV) respetando saltos de línea internos en celdas con comillas y omitiendo comillas dobles residuales.
- Las validaciones de integridad se ejecutan tanto en frontend en tiempo real como en backend antes de persistir pedidos.

- Sistema de votaciones y valoraciones:
  - Valoración de comidas diarias (1 a 5 estrellas con comentario, disponible a partir de las 12:00 PM del mismo día o días posteriores).
  - Valoración del proveedor de alimentos activo (1 a 5 estrellas con comentarios, actualizable en el tiempo con historial de auditoría).
  - Módulo de satisfacción de la comunidad para colaboradores: botón "Ver Satisfacción" que permite ver el promedio general del proveedor, satisfacción de comidas, distribución de estrellas y los 5 últimos comentarios de cada categoría.
  - Panel administrativo de satisfacción con métricas KPI, distribución de estrellas y listado de opiniones.

## Despliegue

1. Ejecuta `clasp push` para subir los archivos al proyecto de Apps Script.
2. Al modificar backend o archivos servidos por `doGet()` (`Code.js`, `index.html`, `js.html`, `css.html`), publica un nuevo deployment de la web app.

## Calendario laboral y excepciones de Google (v7.42)

- Administracion > Calendario muestra los dias libres manuales y los proximos 10 feriados de Google dentro de los siguientes 12 meses, con nombre, fecha y estado. Si Google no esta disponible o faltan permisos, se muestra un aviso y se mantienen los dias libres manuales.
- Desactivar bloqueo permite trabajar una fecha marcada por Google sin editar el calendario externo. Reactivar bloqueo vuelve a impedir pedidos e importaciones y cancela los pedidos activos de esa fecha, con el aviso habitual por correo. Los fines de semana y los dias libres manuales siguen bloqueados aunque se desactive el feriado de Google.
- Las excepciones se guardan por fecha en `Config.GOOGLE_HOLIDAY_EXCLUDED_DATES_JSON` (lista JSON, valor inicial `[]`), administrada solo desde Calendario. Guardar el formulario general de Config no sobrescribe estas excepciones. No son preferencias personales ni avisos descartables: aplican a toda la institucion.
- La importacion semanal consulta el calendario efectivo antes de armar la vista previa. Si hay platos para una fecha bloqueada en una carga de cinco columnas, muestra la fecha y pide corregir Calendario; no omite silenciosamente esos platos. El servidor vuelve a validar todas las fechas antes de escribir y rechaza la importacion si Google Calendar no puede verificarse.
- Ejemplo: para trabajar el viernes 6/11/2026 y descansar el lunes 9/11, desactivar solo el bloqueo del 6 desde Calendario y volver a procesar la importacion del 2 al 6. No se aplica esta excepcion automaticamente.
- Los eventos de Google se consultan en bloque con cache de 5 minutos. Los cambios de excepciones o dias libres invalidan las caches de calendario, menu e inicio; las respuestas de cada accion actualizan el modulo administrativo sin un bootstrap global.
- El calendario de feriados consultado por Apps Script usa el ID `es-us.do#holiday@group.v.calendar.google.com`. La cuenta de automatizacion debe tener acceso a ese calendario regional.
- La nueva clave se crea automaticamente en instalaciones existentes; `Setup.js` tambien la contempla. No requiere ejecutar `setupSheetsAndConfig()`, cambiar hojas, servicios ni scopes. Requiere `clasp push` y actualizar los deployments utilizados por la app y por TI conservando sus URLs.
- Verificacion local: `node --test tests/calendar-holidays.test.cjs`.

## Versionado

- Versión actual: `v7.42`.
- Todo cambio funcional debe incrementar `APP_VERSION` en `Code.js`.
- Sigue siempre las reglas operativas de `AGENTS.md`.

## Pausa global y recuperación del cierre en v7.41

En Administración > Configuración se puede editar el título, subtítulo y texto del aviso, guardar el mensaje, pausar y reanudar el servicio. La pausa se guarda en propiedades compartidas del proyecto con control de edición concurrente. El estado inicial es activo. Los datos cargados se conservan. La pausa bloquea pedidos y cancelaciones, recordatorios, reportes, pruebas y todas las notificaciones por correo. Solo los administradores generales activos mantienen el panel y pueden preparar menús y configuración. Las sesiones abiertas consultan el estado cada 45 segundos y el servidor vuelve a comprobarlo antes de guardar pedidos o enviar correos.

TI conserva la autenticación y las fechas del endpoint. Durante la pausa recibe `ok: true`, `servicioPausado: true`, `existeMenu: false`, `exists: false`, `menu: {}`, `items: []` y `aviso` con `titulo`, `subtitulo` y `texto`. Este estado se consulta antes de cualquier caché. En operación normal se agrega `servicioPausado: false`. Una integración externa debe volver a consultar el endpoint e interpretar el menú vacío para retirar información que haya almacenado.

La reanudación requiere confirmación y conserva los menús vigentes. Los cierres cuya hora prevista ocurrió durante una pausa quedan excluidos de recuperación y del monitor, incluso si el activador se ejecuta tarde. No se envían esos cierres al reanudar. Un correo que Google ya haya aceptado antes de activar la pausa no puede retirarse.

### Migración de una instalación existente

1. Revisar y aprobar esta versión antes de modificar producción. Subir todos los archivos permitidos mediante `clasp push`. Cambiar solo el deployment no actualiza los activadores, que ejecutan el código guardado.
2. Desde la cuenta institucional propietaria, abrir Configuración del proyecto de Apps Script > Propiedades de la secuencia de comandos y crear `AUTOMATION_OWNER_EMAIL` con su dirección institucional real. Esta dirección se configura en el entorno y debe permanecer fuera del repositorio.
3. Desde esa misma cuenta, ejecutar manualmente `installTriggers()`, autorizar los servicios existentes y verificar que termina correctamente. Sin esta propiedad y el inventario autorizado, los activadores anteriores fallarán de forma segura. Conviene realizar estos dos pasos inmediatamente después de subir el código, fuera del horario de cierre.
4. La instalación crea `RegistroCierres` si falta y conserva las hojas existentes. No es necesario ejecutar `setupSheetsAndConfig()` en una instalación existente. El setup de instalaciones nuevas también incorpora la hoja.
5. Publicar una nueva versión y actualizar los deployments de la web app y del endpoint de TI conservando sus URLs. Esta versión no agrega servicios ni scopes. Comprobar el estado del monitor y de los horarios en Configuración.
6. Cada editor que antes creó activadores debe entrar con su propia cuenta a Mis activadores de Apps Script y retirar los del proyecto. Los identificadores ajenos al inventario compartido serán rechazados aunque esos activadores sigan instalados.

La cuenta efectiva debe coincidir con la propiedad institucional. Las llamadas manuales también verifican la cuenta activa. La aplicación guarda solicitudes de cambio de horario sin instalar activadores desde el navegador. El monitor de la cuenta institucional reconcilia cada 15 minutos, verifica los identificadores creados y registra cuándo aplicó los cambios. Mantiene recordatorios, edición de Config, horario de lunes a jueves y horario diferenciado del viernes. Si falta el monitor, la cuenta institucional debe ejecutar `installTriggers()` otra vez.

La protección se aplica a las funciones de la aplicación. Un editor con acceso al código y propiedades puede cambiarlas. Apps Script solo permite enumerar y borrar los activadores de la propia cuenta. Consulta la documentación de [activadores instalables](https://developers.google.com/apps-script/guides/triggers/installable), [identidad de sesión](https://developers.google.com/apps-script/reference/base/session) y [eventos con triggerUid](https://developers.google.com/apps-script/guides/triggers/events).

### Historial, archivos y correo

`RegistroCierres` contiene `clave`, `instante`, `ejecucion`, `origen`, `actor`, `reporte`, `estado` y `detalle_json`. Se agregan eventos por fecha de consumo, modo REAL/TEST y reporte departamental o general. Cada entrega registra destinatarios, intentos, referencias de archivos, huella de los pedidos y formato, errores y conciliaciones. No borrar ni editar este historial ni las propiedades `OPS_*`, que identifican la instalación, activadores, pausas y reservas en curso. Respaldar ambos si se migra el proyecto.

Una reserva compartida bajo ScriptLock evita cierres simultáneos entre fechas, cuentas y doble clic. Caduca a los 10 minutos para cubrir el límite de ejecución normal de Apps Script. El motor deja de iniciar reportes después de cuatro minutos y conserva el resto pendiente. Los PDF y Excel se guardan en la carpeta mensual de respaldos. Se reutilizan archivos con nombre, tipo, contenido y versión coherentes. Si falta el Excel se genera únicamente ese artefacto. Archivos alterados, duplicados o pedidos que cambiaron detienen ese reporte para revisión. Los correos confirmados permanecen completos. Repetir un cierre completo no genera archivos ni envíos adicionales.

MailApp acepta correos sin confirmar entrega al buzón. El estado ENVIADO significa que MailApp terminó correctamente. Se persiste ENVIANDO antes de llamar al servicio. Una excepción o interrupción en esa ventana pasa a INCIERTO y requiere conciliación. Fallos anteriores al envío, como cuota insuficiente o generación de Excel, quedan pendientes recuperables. El [servicio MailApp](https://developers.google.com/apps-script/reference/mail/mail-app) no proporciona una transacción compartida con Sheets.

Los recordatorios se reservan una vez por fecha de consumo y modo en propiedades compartidas. Una campaña interrumpida se conserva y no se reenvía automáticamente en bloque. Revisar sus errores en las ejecuciones de Apps Script antes de intervenir. Las notificaciones secundarias registran fallos en consola sin deshacer cambios de menú o usuarios ya guardados.

### Revisar y recuperar

En Configuración, elegir explícitamente la fecha de consumo y actualizar. Se muestra la hora prevista, el resultado del cierre, pedidos, PDF, correos aceptados y pendientes por reporte. Solo un administrador general activo puede recuperar. La fecha debe ser laborable, haber cerrado pedidos y haber alcanzado su hora de envío. La recuperación usa los destinatarios del servidor y el mismo motor del cierre, sin reabrir pedidos.

El botón detalla los reportes recuperables y solicita confirmación. Solo se realizan las acciones pendientes indicadas. Un cierre sin pedidos se registra como resultado válido sin generar archivos ni correos. No se habilita recuperación en modo prueba, durante pausas, para cierres suspendidos o mientras otro cierre está en curso.

Los reportes anteriores a la instalación o con archivos históricos carecen de evidencia de correo. Los estados HISTÓRICO e INCIERTO ofrecen Conciliar envío. Revisar el contenido de los archivos y evidencia del destinatario o de la administración de correo, registrar una explicación y confirmar si el correo ya salió o falta enviar. Confirmar que falta enviarlo habilita la recuperación posterior. Un PDF por sí solo no demuestra envío. Una discrepancia de pedidos, destinatarios o archivos exige restaurar o investigar los datos originales antes de continuar.

El modo TEST tiene claves de historial independientes, dirige los correos al destino de prueba y no guarda respaldos de producción. Las pruebas del navegador pueden quedar completas para esa fecha y destino, por lo que repetirlas será inocuo. Desactivar TEST antes de recuperar reportes reales.

### Monitor y límites

Un activador independiente revisa cada 15 minutos los cierres esperados de los últimos siete días laborables y sus resultados. Aplica una tolerancia de 30 minutos sobre la hora configurada para cubrir la aproximación de los activadores, incluyendo viernes y feriados. Consulta el calendario histórico necesario y se detiene si Google Calendar no está disponible.

Al detectar omisión, interrupción, fallo, resultado parcial o incierto, intenta alertar a ADMIN_EMAILS, con la cuenta institucional como alternativa si no hay destinatarios. Cada combinación de fecha y estado genera como máximo un intento de alerta. Si su envío falla, se conserva el error en Configuración y en las ejecuciones. No hay reintento automático de una alerta incierta.

Configuración muestra la última ejecución del monitor y señala si lleva más de 45 minutos sin verificar. Un monitor detenido no puede alertar sobre su propia ausencia, por lo que se debe revisar periódicamente esa señal y las notificaciones de fallos de Apps Script de la cuenta institucional. Google aplica [cuotas y límites de ejecución](https://developers.google.com/apps-script/guides/services/quotas) tanto a generación, Drive y correo como a activadores. La detección comparte proyecto, permisos y cuotas con el cierre. Para independencia de esas fallas se requiere supervisión externa.

### Verificación local

Ejecutar `node --test tests/*.test.cjs` para comprobar calendario, aislamiento de activadores, roles, pausa, concurrencia, viernes, cierres vacíos, recuperación parcial, historial antiguo, modo prueba, archivos alterados y resultados inciertos de MailApp. Las pruebas usan servicios simulados y no envían correos reales. Debe comprobarse en un entorno de prueba de Apps Script la autorización institucional, los activadores y las exportaciones de los modelos de Drive antes del despliegue de producción.

La comprobación visual opcional `node tests/ui-smoke.cjs` usa Playwright y Chrome instalados. Permite indicar la ruta del módulo mediante `PLAYWRIGHT_PATH`. Revisa pausa y Configuración en anchos de 390, 720, 1024 y 1440 píxeles y guarda capturas temporales.
