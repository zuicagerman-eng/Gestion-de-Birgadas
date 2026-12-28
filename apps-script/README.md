# SIGBE — Sistema de Gestión de Brigadas (versión 4.28.1)

Aplicación web de Google Apps Script para gestionar las brigadas de emergencia: asistencia a capacitaciones,
avance por persona, brigadistas, cronograma, cobertura, revisión de datos e historial de cambios. Es el
**gestor general**: lo que se hace en la app queda en las hojas y en el historial, y lo que alguien cambie
directamente en el Excel se detecta y se anota.

Es un **proyecto independiente de Apps Script** (no vive dentro de ninguna hoja).

## Archivos del proyecto

| Archivo | Qué es |
|---|---|
| [`SIGBE.gs`](SIGBE.gs) | Backend de la app: lectura de datos (con caché), asistencia, brigadistas, revisión de cambios del Excel, estado, configuración. |
| [`LibroNuevo.gs`](LibroNuevo.gs) | Libro nuevo consolidado (1.0 + lista de asistencia del 2.0), su corte y la tarea automática. |
| [`SincronizarBrigadas.gs`](SincronizarBrigadas.gs) | Utilidades compartidas: abrir archivos, copiar pestañas, respaldos, activador. |
| [`Index.html`](Index.html) | Pantallas y estilos (HTML). |
| [`App.html`](App.html) | Código de las pantallas (JavaScript, sin etiquetas `<script>`). `doGet` lo manda codificado dentro de `Index.html` para que nada lo altere en el camino. |
| [`appsscript.json`](appsscript.json) | Manifiesto: zona horaria, permisos y tipo de publicación. |

## De dónde lee y dónde guarda

| | Antes del corte | Después del corte |
|---|---|---|
| Lista de asistencia "2026 Brigadistas HOLCIM" | **2.0** | Libro nuevo |
| INHOUSE, cronograma, Indicador., temario, Seguimiento y demás | **1.0** | Libro nuevo |
| Historial ("Bitácora SIGBE") | Libro nuevo | Libro nuevo |

Antes del corte, lo que se guarda desde la app llega al libro nuevo ~1 minuto después. Si el 1.0 o el 2.0 dejan
de abrir, la app muestra la copia del libro nuevo **en solo lectura** y lo avisa (guardar ahí se perdería).

> En la versión 3 la app leía la pestaña HOLCIM **oculta** del 1.0 y "Sincronizar" copiaba esa pestaña encima de la
> del 2.0. Eso ya no existe: la lista de asistencia es la del 2.0 y nada la sobrescribe.

## Pantallas

- **Inicio**: brigadistas activos, cumplimiento, contratistas con certificado, cobertura frente a la meta, sesiones
  pasadas sin asistencia, próximas capacitaciones y resumen de la revisión.
- **Tomar asistencia**: sede → sesión (filtros: pasadas sin registrar, próximas, con asistencia, sin fecha, no aplican)
  → lista con buscador, plantas (una o varias), marcar todos, imprimir para firmar, CSV y deshacer. Al **elegir la
  sede**, cada una dice cuántas sesiones ya pasaron sin asistencia (en rojo), cuántas hay esta semana o «Al día» (en
  orden alfabético). En la lista, una barra muestra cuántos tienen la asistencia guardada. Quien tiene una
  restricción médica vigente la muestra en rojo debajo del nombre; quien viene de otra planta («otras plantas») sale
  marcado. **Traer de otra planta** (4.23): para quien es de otra planta y vino a esta sesión (p. ej. de Chía a Nobsa);
  se busca por nombre, cédula o planta, se pulsa **Traer** y queda en la lista solo esta vez, marcado «Asistió» y sin
  cambiar de planta. La marca va a **su propio registro** (le cuenta el módulo): a la sesión de esta lista si le aplica
  en su planta; si no, a la otra sesión del mismo módulo que sí le aplica (la pantalla lo dice). Si el módulo no le
  aplica en su planta, o ingresó a la brigada después, no se puede traer. El historial lo deja con «asistió en
  NOBSA · M6 · Sesión 1». En Listas de asistencia sale en la lista de su planta. Lo pueden usar todos los que toman
  asistencia. **Evidencias de la sesión** (debajo de la lista: primero se marca, después se sube): la lista firmada (PDF
  o foto) y fotos; se ven en una galería y se pueden descargar o quitar (ver «Evidencias» abajo). Las tarjetas de
  sesión dicen si ya tiene lista firmada y cuántas fotos. **En pantallas táctiles** los botones Asistió / No asistió
  son de 50 px y los demás de al menos 44 px; en el celular el botón queda a la derecha del nombre, las descargas
  (Lista Holcim, Imprimir para firmar, CSV) van juntas en **Descargar**, y la barra de guardar trae Descartar y Revisar
  y guardar del mismo ancho.
- **Avance por planta**: planta × módulo (filtro de una o varias plantas) con el % de brigadistas propios activos que asistieron entre los que ya debían
  tomarlo (la sesión aplica y su fecha pasó); "·" con la próxima fecha si aún no le toca y "—" si no aplica. Clic en un %
  abre esa lista de asistencia. Sin detalle por persona (eso está en la ficha de cada brigadista). CSV.
- **Menú** agrupado: Inicio · *Día a día* (Tomar asistencia, Cronograma, Listas de asistencia) · *La brigada*
  (Brigadistas, Restricciones médicas, Cobertura, Avance por planta) · *Consultar* (Temarios, Otras hojas) ·
  *Administración*, **plegada** (Revisión de datos, Historial de cambios, Registro de ingresos, Estado del sistema; el
  contador de la revisión se ve en el grupo cerrado; se recuerda abierta o cerrada en cada equipo) · Configuración y
  Ayuda. Cada pantalla lleva junto al título el ícono de su grupo y una línea que dice para qué es; lo largo está en
  **¿Cómo funciona?**.
- **Brigadistas en el celular** (menos de 768 px): la tabla pasa a **tarjetas** (el mismo HTML, otra forma): nombre y
  estado arriba, la planta, y los datos con su etiqueta (C.C., Grupo, Ingreso, empresa, Clase I, Retiro); lo que falta
  sale «falta» y un solo botón **Completar N datos** abre la ficha en el primero. El buscador queda a la vista y el resto
  de filtros (grupos, plantas, estado, empresas, datos y **Orden**) tras **Filtros**, que dice cuántos hay puestos.
  Arriba, **Registrar brigadista** y **Más** (Descargar, Traer faltantes, Editar en la tabla). Editar en la tabla
  también funciona en las tarjetas. En el computador la tabla no cambia.
- **Celular** (menos de 768 px): barra fija abajo con Inicio, Asistencia, Cronograma, Brigadistas (Ambipar: Listas) y
  **Más** (abre el menú completo); botones de 56 px. La barra de guardar asistencia y los avisos quedan encima de ella.
- **Brigadistas**: chips **Holcim / Geocycle / Transcem / Fundación Holcim / Contratistas** (los propios se separan por
  su empresa; los cuatro cuentan como personal propio en Cobertura). En la lista Holcim, la **Empresa** se elige de una
  lista con las divisiones de Holcim: **Holcim, Transcem, Geocycle o Fundación Holcim** (en la ficha, en Editar en la
  tabla y al registrar). Si la hoja trae otra cosa, se muestra «como está en la hoja» hasta que se elija una. En la lista de
  brigadistas, la columna Empresa muestra la división con su color (Holcim, Transcem, Geocycle, Fundación Holcim). En la ficha, **Editar** permite **trasladar** de planta
  (la fila pasa al final del grupo de su nueva planta, antes de su TOTAL; conserva su asistencia; queda en el historial
  como «Traslado de planta»; se puede crear una planta nueva) y marcar **otras plantas** (columna `OTRAS PLANTAS`):
  aparece también en sus listas de asistencia, pero para la meta y el avance cuenta solo en su planta. **Desvincular**
  exige la fecha de retiro (en la ficha, en la tabla y en el servidor); las observaciones del retiro (columna
  `OBSERVACIONES DEL RETIRO`) son opcionales. Al **registrar**, «+ Nueva planta…» crea una planta (p. ej. COR - FUNDACIÓN
  SOCIAL); su sede sale de su nombre. Columnas: Planta, Nombres y apellidos, Cédula, Grupo sanguíneo, Fecha de ingreso, Empresa,
  Brigadista Clase I, Estado y Fecha de retiro (solo si no está activo). Filtros por tipo, planta, estado, empresa y
  "datos por completar" (en **Planta** y **Empresa** se pueden marcar varias a la vez); lo que falta aparece como **Completar**. **Editar en la tabla** convierte las celdas en
  desplegables y fechas y guarda todo junto (con confirmación). Si la hoja no tiene la columna de un dato, la app la
  crea al final de los encabezados al guardar el primero. Ficha con sus sesiones y registro de personas nuevas.
  En la ficha, cada sesión tiene una casilla **Asistió**: se marcan o desmarcan varias (o **Marcar todas las ya
  realizadas**) y **Guardar asistencia** las guarda juntas en una sola llamada (con Deshacer). Las sesiones con fecha
  futura muestran **Aún no**. Si se cierra la ficha con cambios sin guardar, pregunta. Lo usan los tres tipos de usuario.
  Grupo sanguíneo: O+, O-, A+, A-, B+, B-, AB+, AB-. Clase I: 41 horas / 21 horas / Pendiente (los datos viejos, como «Sí» o «46 horas», se ven
  tal cual hasta que se cambien).
- **Cronograma**: próximas / pasadas / por definir / no aplican, filtros por planta (varias), mes, tema y estado; botón para abrir la asistencia.
  **Programar / Editar** cambia la fecha (Holcim), la fecha Ambipar, el estado, # brigadistas y observaciones de una planta,
  y puede pasar la fecha y el estado a otras plantas de la misma fila. "No aplica" pone `-`; desde **No aplican** se habilita.
  **Nuevo módulo** crea 4 columnas en la lista de asistencia (Sesión 1 y 2 con casilla, antes del cumplimiento) y su fila en
  el cronograma (en su mes, con prefijo de líneas si no es para todas) con la etiqueta `(M12)`, que es la que los une.
  También convierte en módulo un entrenamiento que ya está en el cronograma sin columnas (p. ej. Espacios confinados).
  **Programar / Agregar sesión** da otra sesión de un módulo en una planta (p. ej. una Sesión 2 o 3 del M7 en Teleport): si la planta
  ya tiene esa sesión con "-" en ese tema, la habilita; si no, agrega un bloque "Sesión N" de columnas junto a los de la
  planta en el cronograma (con "-" en los demás temas) y, si hace falta, las columnas `M7_Sesión_3` en la lista.
  Los módulos nuevos quedan con "-" en las sesiones extra que casi ningún tema usa.
- **Inicio** (la primera pantalla): saludo con el tipo de usuario, las sedes y la hora de los datos; **¿Qué quiere
  hacer?**, una tarjeta por tarea según el tipo de usuario (Gestor y Holcim: Tomar asistencia, Programar sesiones,
  Brigadistas, Cobertura, Listas de asistencia, Restricciones médicas; Ambipar: Tomar asistencia, Poner la Fecha Ambipar,
  Listas, Restricciones, Avance por planta, Temarios), cada una con sus cifras (esta semana, sin registrar, sin fecha,
  por completar, % de la meta…); **Esta semana** (las sesiones de los próximos 7 días, con botón a su asistencia) y
  **Necesita atención** (sesiones pasadas sin asistencia, sin Fecha Holcim, sin Fecha Ambipar desde este mes, datos por
  completar y errores de la revisión, cada uno con el botón que lleva a esa lista). Debajo, **Cómo vamos**: *Asistencia
  a las capacitaciones* (personal Holcim: asistencias registradas frente a las esperadas en los módulos ya dictados,
  brigadistas al día, contratistas con 0256, asistencia por sede), *Cobertura de brigadistas* (Indicador frente a la
  meta del 20 %), próximas capacitaciones y revisión de datos.
- **Cronograma en calendario**: arriba, **Lista | Calendario** (se recuerda en cada equipo). El calendario muestra un mes
  en semanas de **lunes a domingo**, con los mismos filtros de sedes, plantas, tema, estado y búsqueda (no los de
  «cuándo» ni el mes: se cambia de mes con las flechas, y «Este mes» vuelve). Cada sesión es una etiqueta con el color y
  el símbolo de su estado (• programada, ! pendiente, ✓ realizada, ✕ cancelada); al tocarla se abre **Editar**. Si un
  día tiene más de 3, «+N más» las muestra todas. Hoy va resaltado. En el **celular**, cada semana es una tarjeta con la
  tira de los 7 días (cuántas sesiones tiene cada uno) y debajo sus sesiones, con el botón de asistencia. Las sesiones
  sin fecha no salen en el calendario: un enlace las muestra en la lista («Por definir»). Desde el Inicio, «Necesita
  atención» siempre abre la lista con su filtro. En el celular, el encabezado trae **Programar / Agregar sesión** y
  **Más** (Nuevo módulo y, para los gestores, Alertas de pendientes), y plantas, mes, tema y estado van tras **Filtros**.
- **Cronograma**: filtro nuevo **Sin Fecha Ambipar** (con Fecha Holcim desde este mes, sin Fecha Ambipar, ni realizada ni
  cancelada); es el mismo que usa «Necesita atención».
- **Cobertura**: una tarjeta por planta del *Indicador.* con % de la meta, brigadistas, requeridos y personal, y el
  detalle por empresa. **Brigadistas = los activos en las listas de la app** (lista de asistencia Holcim y contratistas
  registrados en la plataforma); del Indicador solo se toma el **personal** (meta = 20 %, redondeada hacia arriba). Cada
  brigadista va a la fila de su planta y empresa (Holcim → fila "Holcim…"; contratistas → la de su empresa); si su empresa
  no está en el Indicador se avisa. **Traer faltantes** (en Brigadistas) busca en otras pestañas del 1.0 y el 2.0 personas
  que no están en las listas, para registrarlas en la app. El Inicio muestra la misma vista de Cobertura.
- **Sede** (arriba): se pueden elegir varias a la vez (o "solo" una); todas las vistas filtran por esas sedes.
- **Restricciones médicas**: vienen de **GSTOR** (que las toma del D6, columna «RESTRICCION MEDICA», junto con el
  vencimiento del examen médico) por el puente (`accion: 'restricciones'`; ver `PROMPT_GSTOR_RESTRICCIONES.md`), con caché
  de 6 horas que la tarea de cada hora renueva. «Sin restricción» cuenta como que no tiene. Lo que se ajuste en SIGBE
  **manda** sobre lo de GSTOR (también «sin restricción» a propósito) y se ve «ajustada en SIGBE» junto a lo que dice
  GSTOR; **Volver a la de GSTOR** quita el ajuste. El D6 no se toca. Se editan **en la ficha del brigadista** (Editar → «Restricción médica» y «vigente hasta»,
  con los demás datos; vacío = se levanta). Ambipar, que no edita los demás datos, tiene en la ficha el botón
  **Restricción médica**. También hay una pantalla con la lista (Asistencia y capacitaciones → Restricciones médicas).
  La registran Ambipar, Holcim o un gestor. Se guardan aparte de la lista de brigadistas, en la pestaña
  `Restricciones médicas SIGBE` del libro de registro: cada cambio es una fila nueva (queda la historia) y vale la última
  de cada cédula. Salen en rojo en la lista de asistencia y en la ficha. El historial de cambios solo dice «registrada /
  actualizada / levantada», sin el detalle (es un dato de salud).
- **Revisión de datos**: posibles errores con filtros por gravedad y tipo (ver abajo).
- **Historial de cambios**: lo hecho desde la app y lo detectado en el Excel, con filtros y CSV.
- **Temarios** y **Otras hojas** (Seguimiento, Datos de contacto, Evacuadores…): consulta con buscador y filtros.
- **Estado del sistema** (archivos, tarea, respaldos, diagnóstico, "Actualizar ahora") y **Configuración**.

## Entrada y tipos de usuario

Para ver cualquier dato hay que entrar con **usuario y clave** (no hay acceso público ni de consulta). Cada ingreso y
cada intento fallido quedan en la pestaña **"Ingresos SIGBE"** y se ven en **Registro de ingresos** (gestor y Holcim).

| Tipo | Qué puede hacer |
|---|---|
| **Gestor** (el usuario principal, `SIGBE_USUARIO`) | Todo, y es el único que crea, desactiva o elimina usuarios y cambia la configuración (archivos, tarea automática). |
| **Holcim** | Ve y cambia todo: asistencia, cronograma (la **Fecha Holcim**; la Fecha Ambipar la pone Ambipar, y un gestor puede poner las dos), módulos, sesiones, brigadistas, Indicador, traer faltantes. No administra usuarios ni la configuración. |
| **Ambipar (proveedor)** | Toma asistencia. En el cronograma pone la **Fecha Ambipar**, el estado, las observaciones y el # de brigadistas, **programa sesiones** (también habilita las que tienen "-") y **crea módulos**. No cambia la Fecha Holcim ni edita brigadistas o el Indicador. Su menú es lo mínimo: Inicio (tareas, esta semana, lo pendiente e indicadores), Tomar asistencia, Cronograma, Listas de asistencia, Restricciones médicas, Avance por planta, Temarios, Ayuda y **Mi clave**; el servidor tampoco le entrega historial, otras hojas, estado del sistema, configuración ni usuarios. |

El gestor crea los usuarios en **Configuración → Usuarios** (usuario, nombre, correo, tipo, sedes y una clave temporal
generada), les pone una clave nueva, los desactiva o los elimina. **La clave temporal le llega al usuario por correo**
(al crearlo y con *Nueva clave*); no queda guardada en ningún lado ni en el historial. Si no tiene correo o el envío
falla, la app se la muestra al gestor una sola vez para que se la pase en privado. Quien entra con una clave temporal va
directo a **Mi usuario y clave** y no puede usar otra pantalla hasta cambiarla (la tabla de usuarios muestra *clave
temporal* mientras tanto).

**Los usuarios de Holcim entran con la clave del gestor** (no tienen clave propia ni "Nueva clave"): al crearlos les llega
un correo con su usuario, sin la clave, y el gestor se la pasa. No pueden cambiarla; si el gestor cambia la suya, les
llega un aviso por correo (sin la clave). Si un usuario pasa de Holcim a Ambipar, necesita su propia clave (*Nueva clave*).

**Cargar ahora y enviar el acceso después:** al agregar un usuario se puede desmarcar *Enviar el acceso por correo
ahora*. Queda cargado como **acceso por enviar**: todavía no puede entrar ni recibe avisos. Cuando se quiera, el botón
**Enviar acceso** (en su fila, o *Enviar acceso a los N* arriba de la tabla) le manda el correo: a los de Ambipar con una
clave temporal generada en ese momento; a los de Holcim, su usuario (entran con la clave del gestor). Las claves se guardan cifradas con sal en `SIGBE_USUARIOS`. Un usuario desactivado o eliminado pierde la sesión
al instante. El historial muestra quién hizo cada cambio, p. ej. `ambipar (Ambipar)`. Los permisos se revisan en el
servidor, no solo en la pantalla.

## Ayuda dentro de la app

- **¿Cómo funciona?** junto al título de cada pantalla: un panel lateral que explica esa pantalla según quién entró
  (Gestor, Holcim o Ambipar). Dice para qué sirve, el paso a paso, lo que esa persona puede hacer ahí y lo que hace otra.
- **Ayuda** (menú): el tipo de usuario con lo que puede y lo que no, sus pantallas, tareas paso a paso, «Si algo no sale»
  y una tabla de quién puede hacer qué. Los detalles técnicos (1.0, 2.0, corte) solo los ve el gestor.
- **Bienvenida**: la primera vez que cada usuario entra en un equipo (si tiene clave temporal, después de cambiarla). Se
  puede volver a ver desde Ayuda.
- A Holcim y a Ambipar no se les muestra de qué archivos salen los datos (1.0 / 2.0), solo la hora.
- Los textos están en `App.html` (`AYUDA`, `PERMISOS`, `TAREAS`, `FALLAS`). Si cambia un permiso, actualícelos.

## Conexión con GSTOR (personal de Holcim)

Con GSTOR conectado, **el personal de Holcim entra a SIGBE con su usuario (la cédula) o su correo y su clave de GSTOR**.
SIGBE no guarda esas claves: le pregunta a GSTOR cada vez, con una llave de puente que solo conocen los dos. Si en GSTOR
le cambian la clave, lo desactivan o lo bloquean, también aplica en SIGBE; los intentos fallidos cuentan junto con los
de GSTOR. Con la clave temporal de GSTOR no entra: primero la cambia en GSTOR.

- **Quien está en GSTOR y no en SIGBE** entra solo: SIGBE lo crea como **Holcim** con la sede de su planta del maestro
  de Personal (HC-CALI y HC-PALMIRA → Valle, HC-TUNJA → Boyacá, HC-NOBSA CEMENTO → Nobsa…) y con avisos por correo. Si su
  planta no corresponde a ninguna sede, queda sin sede y sin avisos (el gestor se las pone). Queda en el historial.
- **Holcim creado en SIGBE**: si tiene usuario en GSTOR, entra con esa clave (la del gestor ya no le sirve); si no lo
  tiene, o GSTOR no responde, con la clave del gestor.
- **Ambipar** sigue con su propia clave de SIGBE.
- En la tabla de usuarios salen como *clave de GSTOR*; la cambian en GSTOR.
- **Personal de GSTOR** (Configuración, solo los gestores): trae a todos los usuarios de GSTOR con su planta y deja
  asignarles **una o varias sedes** antes de que entren (*Usar la sede sugerida* pone la de su planta a todos los que
  faltan). Al guardar quedan en SIGBE como Holcim, con su nombre y correo de GSTOR.
- **Gestores nombrados:** el usuario principal (`SIGBE_USUARIO`, p. ej. Holcim2026) puede darle a un usuario de Holcim el
  tipo **Gestor**: administra usuarios, configuración y el personal de GSTOR, entrando con su clave de GSTOR. Solo el
  principal nombra o quita gestores, y a un gestor solo lo elimina el principal. El principal queda como cuenta de
  respaldo: no depende de GSTOR.

**Para conectarlo:** en GSTOR, publicar la versión con el puente para SIGBE y correr `prepararPuenteSigbe` en el editor;
en SIGBE, poner las propiedades del script `GSTOR_URL` (URL /exec de GSTOR) y `GSTOR_PUENTE` (la llave que dio
`prepararPuenteSigbe`), correr `probarGstor` en el editor (pide permiso para llamar a otra URL) y publicar versión nueva.
*Estado del sistema* muestra si la conexión funciona.

## Alertas de pendientes del cronograma (solo los gestores)

En **Cronograma → Alertas de pendientes** (solo lo ven los gestores) se revisa, leyendo el cronograma en ese momento,
qué falta en cada sesión **del mes en curso** (se puede elegir otro mes; cuentan las que tienen fecha en ese mes y las
que no tienen fecha y están en la fila de ese mes; no cuentan las que no aplican ni las realizadas o canceladas), y se
avisa por correo **a quien le toca**:

| Pendiente | Le llega a |
|---|---|
| Falta la **Fecha Holcim** | los usuarios de Holcim de esa sede (con correo y avisos activos) |
| Falta la **Fecha Ambipar** (hay Fecha Holcim) | solo a Ambipar |
| Las dos fechas **no coinciden** | a los dos |

- Desde 4.26 sale **un solo correo para todos** (no uno por persona): en «Para» los de Holcim y Ambipar a quienes les
  toca algo, en «CC» los de «Siempre con copia a» (propiedad `SIGBE_ALERTAS_COPIA`), todos a la vista. El correo trae un
  grupo por tipo de pendiente que dice **a quién le toca**, con sede, planta, sesión, tema y las dos fechas. Quien envía
  no se pone a sí mismo (salvo que esté en copia).
- En el detalle, **cada pendiente tiene su casilla** (y una para todos los de cada grupo): el que se desmarca no va en
  ningún correo, y a quien no le queda nada no le llega correo.
- En el detalle, cada sesión dice **a quién le toca** («Le toca a»). En la lista de personas hay una casilla por cada
  una, todas marcadas: si el gestor le quita la marca a alguien, esta vez no va en el correo (sale tachado).
- Lo que no tiene a nadie de su lado en esa sede (sin usuario de Holcim con correo, o sin nadie de Ambipar) igual va en
  el correo, marcado, y lo ven los de copia.
- Si el cupo diario de correos de la cuenta de la app no alcanza, no se envía nada y se avisa. Queda en el historial
  («Alertas de pendientes») y en la ventana se ve cuándo se enviaron la última vez. Solo sale cuando el gestor pulsa el
  botón (no hay envío automático).

## Listas de asistencia (formato Holcim)

Menú **Listas de asistencia** (todos los usuarios, de sus sedes). Cada sesión de un módulo en una planta, con su fecha
del cronograma, es una **lista**, armada con lo cargado en SIGBE: las personas de esa planta convocadas (la sesión les
aplica y tienen fecha de ingreso, como en Tomar asistencia) y las que ya tienen la asistencia marcada. No se sube nada.
**Solo salen las sesiones en las que ya se tomó asistencia** (al menos una persona marcada).

- Cada persona con **✓ Asistió** o **✗ No asistió** según lo marcado en SIGBE. Pastillas: en la lista, asistieron, no
  asistieron y «Lista firmada subida» (si la sesión tiene la lista firmada en Evidencias). Para una lista en blanco para
  firmar sigue «Imprimir para firmar» en Tomar asistencia.
- Filtros: buscar (módulo, planta, persona, cédula, fecha), mes, módulo y estado (completas o con faltantes).
- **Excel** (lo que se ve): hojas «Resumen» (una fila por lista) y «Personas» (una por persona, con **Código de
  empleado** y la cédula como números).
  Se arma en el navegador con SheetJS (cdn.jsdelivr.net).
- **PDF en formato Holcim**: el servidor llena **una copia** de la plantilla oficial «Lista de asistencia» (la misma de
  Capacitaciones y GSTOR), la exporta a PDF y **borra la copia** aunque falle; no queda nada guardado. Celdas: curso E5,
  fechas D6 y H6, instructor D7 (Ambipar), duración H7, interno/externo D8 (Externo), modalidad E10 (si el cronograma dice
  virtual o presencial), lugar H10 (la planta), texto E17; la tabla va desde la fila «N°» hasta el texto legal y se
  agregan filas con el mismo formato si hacen falta. Columnas: N.º, **código de empleado**, nombre, planta, (correo), empresa,
  (calificación), asistencia. Varias listas salen en un **.zip** (hasta 60 a la vez; más de 10 pide confirmación).
  También desde **Tomar asistencia → Lista Holcim (PDF)**.
- La plantilla se configura una vez en **Configuración → Archivos → Plantilla de la lista de asistencia** (propiedad
  `SIGBE_PLANTILLA_ASISTENCIA`, o `PLANTILLA_ASISTENCIA` como en Capacitaciones); tiene que estar compartida con la cuenta que ejecuta la app.
- **Código de empleado (4.28)**: la plantilla pide el código del trabajador (el número de SAP), no la cédula. En
  **Configuración → Archivos → Libro con el código de empleado** se pega el enlace del libro de GSTOR (o del maestro de
  Personal): SIGBE busca primero las pestañas «PERSONAS» y «Personal» y, si no sirven, cualquier otra; encuentra sola
  la columna de la cédula (CEDULA, Cédula, Documento, **Número ID** del archivo de SAP…) y la del código (SAP, **Nº
  pers.** o «Nº», No. de Empleado, Código de empleado…; no las de centro de costo, cargo, posición ni función) y revisa
  que debajo haya números: así, en el archivo de SAP tal como sale, no toma «Número de personal» (que allí es el
  **nombre**) ni un consecutivo 1, 2, 3. Cruza por cédula (con o sin puntos). **Quien no está ahí sale con su
  cédula.** Al guardar dice qué pestaña y columnas usó y cuántas personas tienen código; si no sirve, por qué. **No es
  una copia ni hay que traer nada:** el enlace se pega una sola vez y SIGBE lee el libro; guarda lo leído mientras el
  libro no cambie (mira en Drive su última modificación), así que cuando el maestro se actualiza (el corte mensual) la
  siguiente lista ya sale con los datos nuevos. También se puede poner como propiedad del script. El aviso al generar los PDF
  dice cuántas personas salieron con código. Propiedad: `SIGBE_LIBRO_CODIGOS`, o `PERSONAL` como en GSTOR y
  Capacitaciones (sirve cualquiera de las dos; al guardar desde Configuración queda una sola); el libro tiene que estar
  compartido con la cuenta que ejecuta la app.

## ¿A qué correo le escribe SIGBE?

SIGBE le escribe a cada usuario al **correo de su usuario** (Configuración → Usuarios). El del usuario principal está en
la propiedad `SIGBE_CORREO` y se cambia en Usuarios, en su fila → Editar. Los correos salen **desde la cuenta dueña de
la app** (la que publicó). En **Configuración → Mi usuario y clave → Mis correos de SIGBE** cada usuario ve a qué
dirección le llegan y tiene **Enviarme un correo de prueba** (dice a qué dirección fue y desde qué cuenta salió; uno
cada 5 minutos).

## Recordatorio automático: registrar la asistencia

En **Cronograma → Alertas de pendientes** (solo los gestores) hay un interruptor **«Recordatorio automático: registrar
la asistencia»**. Encendido, crea un activador diario (`sigbeRecordatoriosAsistencia`, a las **7 a. m.**, entre las 7 y
las 8) que:

- Busca las sesiones que fueron **hace 1 a 5 días** (4.27; antes 3), le aplican a la planta y **no tienen ninguna
  asistencia registrada** (cuentan también los de «otras plantas»; las canceladas y las de hoy no). Apenas alguien
  registra la asistencia, la sesión sale; a los 5 días deja de avisarse (y sigue en «Necesita atención» del Inicio).
- **Cada sesión trae su enlace «Tomar asistencia»** (4.27): abre SIGBE directo en la lista de esa sesión, en su sede y
  planta (`…/exec?ir=asistencia&sede=…&ses=M3|1&pl=…`). Si no hay sesión iniciada, primero pide entrar y después la
  abre. Si la sesión ya no existe, abre la sede y lo avisa.
- **Probar solo a mí** (4.27): manda el mismo correo únicamente al gestor que lo pulsa, con las sesiones pendientes de
  hoy (y dice a quiénes les llegaría el envío real) o, si hoy no hay nada pendiente, con las sesiones más recientes de
  ejemplo. No cuenta como el envío del día y queda en el historial. La ventana también dice **a qué correo le escribe
  SIGBE** a quien la abre (o que no tiene correo).
- Envía **un solo correo para todos** (4.26): en «Para» los usuarios con correo y avisos activos de esas sedes
  (Holcim, Ambipar y los gestores, que tienen todas) y en «CC» los de **«Siempre con copia a»**. Trae un grupo por
  sede con la **planta**, el módulo y la sesión, la fecha, si es el aviso 1, 2 o el último, y **quién responde** por
  esa sede (Holcim y Ambipar, o «nadie con correo»), más el enlace a SIGBE.
- Una sola vez por día; si el cupo de correos no alcanza, no envía nada y lo dice. Queda en el historial
  («Recordatorio de asistencia») y en la ventana se ve la última vez y cuántas sesiones irían hoy. **Enviar ahora**
  lo manda en el momento (para probar o ponerse al día).
- Propiedades: `SIGBE_RECORDATORIOS` (encendido), `SIGBE_RECORD_HOY` (día del último envío), `SIGBE_RECORD_ULTIMO`.
  El activador solo lo corre la tarea programada o la cuenta dueña; desde la app solo los gestores lo encienden,
  apagan o envían a mano.

## Diseño (4.26)

- Letra de **12 px o más** en todo (las etiquetas de colores, el menú, el calendario) y contraste de **4,5:1** como
  mínimo; los nombres de las personas se muestran en mayúsculas y minúsculas (más fáciles de leer; en las hojas siguen
  igual).
- Botones con bordes suaves; en pantallas táctiles nada mide menos de 40 px.
- **Celular**: una sola fila arriba (menú, sede, leer de nuevo y salir) y sin el texto de ayuda bajo cada título (sigue
  en «¿Cómo funciona?»). Las etiquetas largas se parten en vez de salirse de la pantalla (también a 320 px).
- **Tomar asistencia**: buscar, «Marcar todos / Quitar todos» juntos, «Traer de otra planta» y el interruptor «Ver
  también a quienes no les toca» en una fila; quien no aplica se ve en gris claro, legible.
- Filtros que se reparten el ancho (ya no queda un desplegable solo en otra fila). En el Inicio, la cifra de cada sede
  no se parte. El número de Administración en el menú son los **errores** de la revisión (el mismo del Inicio).
- Revisión con ojos nuevos (lectura y comprensión), lo que se cambió: en el celular el **Inicio abre con lo pendiente**
  (Esta semana y Necesita atención) y después las tareas; la tarjeta del cronograma se llama **Cronograma**; las cifras
  cuadran (la pestaña Revisión muestra los mismos errores que «Necesita atención»; «Brigadistas propios activos» dice
  cuántos aún no tienen módulos dictados); colores solo cuando dicen algo (verde/naranja/rojo por estado); textos sin
  jerga («sesiones sin fecha: le toca a Holcim ponerla», «esperan la fecha de Ambipar», restricción «del examen médico»,
  «Ingresó a la brigada después: esta sesión no le cuenta»); trato de tú en toda la app («¿Qué quieres hacer?»).
- **Tomar asistencia**: arriba, **«Más cerca de hoy»** (hasta 3 sesiones de una semana atrás a una adelante); los
  filtros sin nada no se muestran; «Imprimir para firmar» y el CSV van en **Más**.
- **Listas de asistencia**: una sola etiqueta por lista («6 de 11 asistieron» o «Todos asistieron»).
- **Brigadistas**: Holcim en azul suave y Transcem en verde azulado (ya no en el amarillo de «Completar»).
- **Alertas**: «Enviar el correo (N destinatarios)» y el cupo dice cuántos usa este correo.

## Carpeta de Drive «Brigadas» (4.25)

- En **Configuración → Archivos → «Carpeta de Drive donde se guarda todo»** un gestor pega el enlace de una carpeta de
  Drive (puede estar en una unidad compartida). Hay que compartirla como **editor** con la cuenta de la app.
- Adentro SIGBE usa la carpeta **Brigadas** (o la enlazada, si ya se llama así) y crea lo que falte:
  **Brigadas / sede / módulo** (p. ej. `Brigadas / NOBSA / M6 - PRIMEROS AUXILIOS`). Un módulo se reconoce por su clave:
  si ya hay una carpeta que empieza por «M6 », se usa esa.
- Ahí quedan: las **listas de asistencia de Holcim** que se generan (desde Listas de asistencia o Tomar asistencia →
  Lista Holcim; si se vuelve a generar la misma, la anterior va a la papelera de Drive), las **listas firmadas**, las
  **fotos** y los **certificados**. El aviso al generar o subir dice dónde quedó.
- Sin carpeta configurada todo sigue como antes (evidencias en la carpeta de la app; las listas generadas solo se
  descargan). Si la carpeta no abre, la evidencia queda en la carpeta de la app y la pantalla lo dice. Lo que ya se
  había subido antes no se mueve.

## Evidencias (lista firmada y fotos de cada sesión)

- Desde **Tomar asistencia**, en cada sesión: **Subir lista firmada** (PDF de hasta 5 MB, o foto) y **Subir fotos** (varias
  a la vez). Las fotos se reducen en el navegador (máx. 1600 px) y se guarda una miniatura.
- Los archivos van a la carpeta de Drive **«SIGBE Evidencias (listas firmadas y fotos)»** de la cuenta dueña (privada: se
  ven desde la app) y quedan anotados en la pestaña `Evidencias SIGBE` del libro de registro (sede, sesión, quién, cuándo,
  miniatura). La app solo abre archivos que están en esa pestaña.
- **Subir certificado** (4.24, solo Ambipar: los demás ven el botón apagado con «solo Ambipar», y el servidor lo rechaza): un PDF de hasta
  5 MB o una foto por sesión y sede. Queda en la galería con la etiqueta «Certificado» y la tarjeta de la sesión lo dice.
  Al subirlo, SIGBE envía **un correo con el archivo adjunto** a los usuarios de Holcim (y gestores) de esa sede con
  correo y avisos activos, más los de «Siempre con copia a» de las alertas (cada uno en copia oculta). Si no hay a quién
  avisar o no queda cupo de correo, el certificado igual se guarda y la pantalla lo dice. Queda en el historial.
- Las suben los tres tipos de usuario; **quitar** solo quien la subió o un gestor (el archivo va a la papelera de Drive,
  30 días, y la fila queda marcada como quitada).

## Hoja PANEL (para el Panel del Centro de formación)

SIGBE deja la cobertura de brigadistas escrita en una hoja **`PANEL`**, igual que GSTOR deja la suya. El Panel la lee con su
propiedad `ID_SIGBE`. Tiene el nombre en la columna A y el valor en la B, una fila por dato y sin encabezados:

| A | B |
|---|---|
| `cobertura` | % de la meta, sin «%» (el mismo de la pestaña Cobertura del Inicio con todas las sedes; vacío si no hay Indicador) |
| `brigadistas` | brigadistas activos en las listas de la app (Holcim + contratistas) |
| `meta` | brigadistas que pide la meta (20 % del personal del Indicador, por planta y hacia arriba) |
| `plantas cumplen` | plantas que llegan a la meta |
| `plantas` | plantas del Indicador |
| `actualizado` | `aaaa-mm-dd hh:mm` (como texto) |

- Los números salen de **la misma cuenta** que muestran Cobertura y el Inicio: `sigbeCoberturaPlantas_` en `SIGBE.gs`.
  La pantalla ya no hace su propia cuenta; solo filtra por sede.
- Se escribe cada vez que se recalculan los datos y cambió algún número, y además cada hora con `actualizarPanel`.
- Está en el **libro nuevo**, que es el que queda después del corte; si todavía no hay libro nuevo, está en el 2.0. Solo
  se sobrescriben esas seis filas: lo que haya debajo no se toca, la hoja no se borra y no se le da formato. Si no
  existe, se crea. No sale en *Otras hojas*.
- **Instalar, una vez:** en el editor, correr `instalarPanel`. Crea el disparador de cada hora (si ya había uno, lo
  reemplaza), escribe la hoja y dice en el registro qué `ID_SIGBE` poner en el Panel. Si después se crea el libro nuevo,
  hay que correrlo otra vez y cambiar `ID_SIGBE`.

## Correos y avisos

Cada usuario tiene **correo** (sirve también para entrar: usuario o correo, con la misma clave) y **sedes** (las de la app,
que ya unifican los nombres de las hojas: p. ej. Valle = RMX - Valle, Palmira y Calisur; ninguna = todas). Al entrar, la app
muestra sus sedes. Cuando alguien **crea un módulo o una sesión, pone o cambia la Fecha Holcim, la Fecha Ambipar o el estado
de una sesión, o toma asistencia**, sale un aviso por correo a los usuarios con correo y "Recibe avisos" de esa sede
(Holcim, Ambipar y los gestores) y a los de «Siempre con copia a». Un módulo nuevo avisa a todas las sedes. Cada envío
queda en el historial ("Aviso por correo").

**Un solo correo para todos (4.26).** Los avisos no salen en el momento (mandar correos tarda y gasta el cupo): se
juntan y a los 5 minutos (`SIGBE_MINUTOS_AVISOS`) sale **un único correo** con todos juntos y a la vista (en «Para»
los de las sedes, en «CC» los de copia), con un grupo por sede y una fila por cambio: cuándo, **planta**, qué pasó
(módulo, sesión, fecha de la sesión y cuántos asistieron, con sus nombres) y quién lo hizo. Lo envía la tarea
`sigbeAvisosPendientes`, que la app programa sola; la tarea de cada hora también envía lo que haya quedado. Igual el
certificado (con el archivo adjunto y la planta), el recordatorio y las alertas. Solo los correos de clave (acceso,
clave nueva) siguen siendo uno por persona.

Los correos salen de la cuenta que ejecuta la app (MailApp). Para autorizarlos, el dueño ejecuta una vez **probarCorreo**
en el editor (manda un correo de prueba). Google limita los envíos por día (unos 100 en cuentas Gmail personales, 1.500 en
Google Workspace) y **cada destinatario cuenta**: un correo a 6 personas gasta 6 del cupo.

## Dónde queda lo que se programa

En las mismas pestañas de siempre: el cronograma y la lista "2026 Brigadistas HOLCIM". Hasta el corte se escribe en
el 1.0 (cronograma) y el 2.0 (lista) y el libro nuevo lo copia ~1 minuto después; después del corte, en el libro nuevo,
y la lista se reorganiza sola (fechas y "No aplica") ~1 minuto después. Así el Excel sigue siendo un reflejo fiel y no
hay una segunda base de datos que pueda quedar distinta. La tarea de cada hora guarda el respaldo del día.

## Rapidez

La app pide **una sola vez** todos los datos: vienen con la primera llamada al abrir (`getContexto(token, true)`). El
servidor lee cada pestaña una vez y guarda el resultado en la caché de Apps Script por una hora (la tarea de cada hora
lo renueva con lo cambiado directo en el Excel). Los filtros, la ficha, el avance y la revisión se calculan en el
navegador, sin volver a leer las hojas. Arriba se ve la hora de los datos y el botón ↻ los vuelve a leer.

- Registrar, trasladar, programar el cronograma, agregar sesiones, crear módulos y traer faltantes usan `guardarYLeer`:
  guardan y devuelven los datos ya actualizados en la misma llamada (antes eran dos idas al servidor).
- Guardar asistencia corrige la copia en caché con las casillas escritas, en vez de obligar a releer todo, y para saber
  si una sesión aplica usa esa misma copia (ya calculada con el cronograma): no abre el 1.0 ni lee el cronograma.
- Cada archivo se abre recién cuando se usa (`sigbeFuentes_`): guardar asistencia o datos de un brigadista Holcim no
  abre el 1.0, y guardar el cronograma no abre el 2.0.
- Hasta el corte, la copia al libro nuevo (~1 minuto después de guardar y cada hora) ya no frena los guardados de los
  demás: no toma el bloqueo mientras copia (una marca evita que corran dos copias a la vez; el corte espera a que
  termine). Lo más rápido igual es hacer el corte: desde entonces la app abre un solo archivo.

Cada guardado abre solo los archivos que necesita (el corte lo deja en uno), escribe las filas seguidas de una vez,
lee las propiedades del script una sola vez y no copia el archivo de respaldo con el bloqueo tomado (eso lo hace la
tarea de cada hora). Los correos se envían aparte. En el navegador, las búsquedas esperan a que se deje de escribir.

Medido en 4.26 con datos de prueba (930 brigadistas): en el navegador cada pantalla se dibuja en menos de 50 ms y
marcar a una persona tarda unos 3 ms; lo que se demora es la lectura de Google cuando la copia en caché venció. Al
abrir una sesión, las evidencias (lista firmada, fotos, certificado) se leen en un bloque en vez de fila por fila
(de hasta 41 lecturas a 3).

## Qué sesiones aplican

Las mismas reglas que el libro nuevo (ver la sección siguiente): cronograma con fecha → esa fecha; `-` o gris → no aplica;
planta con una sola sesión → la Sesión 2 no aplica; filas `AGG:`, `CEM:`, `RMX & TQC:` solo para su línea. M8 tiene tres
partes (M8-1, M8-2, M8-3) y cada una es una sesión distinta. La app **no deja marcar** asistencia en una sesión que no
aplica: si sí se dictó, se corrige el cronograma.

**Fecha de ingreso a la brigada:** una sesión con fecha anterior al ingreso de la persona **no le aplica**. No sale en la
lista de esa sesión (una nota dice cuántos quedaron fuera y por qué; "Ver desvinculados y a quienes no les aplica" los
muestra), no cuenta como "no asistió" ni en su cumplimiento, en el avance por planta o en el Inicio, y no se puede
marcar (si la fecha de ingreso está mal, se corrige primero). La fórmula de cumplimiento del libro nuevo hace lo mismo.
Si la persona no tiene fecha de ingreso, para el cumplimiento le aplican todas; pero en **Tomar asistencia** no sale
en la lista hasta que se registre su fecha de ingreso (salvo que ya tenga la asistencia marcada; la nota lo cuenta y
"Ver desvinculados y a quienes no les aplica" la muestra). "Marcar todos" e "Imprimir para firmar" tampoco la incluyen. El **programador
(usuario principal)** y los usuarios de **Ambipar** (que toman la asistencia) sí ven en Tomar asistencia a todos los
activos a quienes les aplica la sesión, aunque no tengan fecha de ingreso (salen con «sin fecha de ingreso»); «Marcar
todos» e «Imprimir para firmar» también los incluyen para ellos.

**Por sesión o por persona:** en *Tomar asistencia* se marca a todos los de una sesión; al tocar el nombre de alguien se
abre su ficha, donde se marcan sus sesiones (también desde *Brigadistas*).

## Revisión de datos

| Tipo | Gravedad |
|---|---|
| Asistencia marcada en una sesión que no aplica · cédula repetida | error |
| Datos incompletos del brigadista (botón Completar) · sesión pasada sin ninguna asistencia · Seguimiento dice que se dictó y la lista no tiene asistentes · asistencia en fecha futura · asistencia antes de la fecha de ingreso · fecha de la lista distinta al cronograma · cédula vacía o rara · planta sin cronograma · Indicador distinto a las listas | aviso |
| Mismo nombre con cédulas distintas · activo sin asistencias · contratista sin certificado · sesión pasada que sigue "Programada" · sesión sin fecha · Seguimiento con otra cantidad de asistentes | para saber |

El cruce con **2026 Seguimiento** se hace por tema y fecha (los nombres de planta no coinciden entre pestañas).

## Cambios hechos directamente en el Excel

La tarea automática (`libroNuevoActualizar`, cada `SIGBE_CADA_HORAS` horas) guarda una "foto" de los datos (personas,
estados, certificados, marcas de asistencia, fechas y estados del cronograma) en la carpeta de respaldos y la compara con
la anterior. Lo que cambió y **no** está en el historial como hecho desde la app se anota como *Excel (detectado)*.

## Libro nuevo consolidado ("Gestión de Brigadas 2026")

Un solo archivo que reemplaza al 1.0 y al 2.0. Se llena solo y se mantiene al día hasta el **corte**; después
del corte se trabaja únicamente en él y el 1.0 y el 2.0 quedan como histórico.

**Qué contiene**

- Del **1.0**: todas las pestañas **visibles**, tal cual (mismo nombre, datos, fórmulas, colores, tablas,
  desplegables). Las ocultas no se traen.
- Del **2.0**: la pestaña **2026 Brigadistas HOLCIM** (lista de asistencia), con el mismo nombre, ubicada antes
  de *2026 Brigadistas INHOUSE* y **organizada con el cronograma del 1.0**:

| En el cronograma, para la planta y la sesión | En la lista de asistencia |
|---|---|
| Fecha | Esa fecha en la columna *Mx_Sesión_n* y casilla de asistencia habilitada. |
| `-` o fondo gris | Texto **No aplica**, celda gris, **sin casilla** y no cuenta en el cumplimiento. |
| Vacía (aún sin fecha) | Se deja lo que diga el 2.0 (o vacío) y la casilla habilitada. |
| La planta tiene una sola sesión | La *Sesión 2* de todos los módulos: **No aplica**. |

  Se quitan los textos de explicación ("FECHA SEGÚN CRONOGRAMA…"). Las marcas de asistencia del 2.0 se conservan.
  *Cumplimiento del (los) Módulo(s)* y *% de cumplimiento* quedan con fórmula: módulos asistidos sobre módulos que
  aplican y cuya fecha ya pasó (en un módulo con dos sesiones basta asistir a una). Las filas TOTAL suman las de su planta.

**Cómo se relaciona cada módulo con el cronograma** (columna ENTRENAMIENTO del 1.0)

| Módulo | Fila del cronograma |
|---|---|
| M1 | Primer auxilio |
| M2 | Planes de prevención, preparación y respuesta |
| M3 | Sustancias peligrosas (MATPEL) |
| M4 | Eléctrico |
| M5 | Alturas (comparte celda con espacios confinados) |
| M6 | Vehicular |
| M7 | Sismo |
| M8-1, M8-2, M8-3 | 1.ª, 2.ª y 3.ª fila "Resolución 0256" |
| M9 | Acuático de la línea de la planta (AGG, CEM o RMX & TQC) |
| M10 | Minería de la línea de la planta (AGG o CEM) |
| M11 | Harina caliente (CEM) |

Las filas con prefijo (`AGG:`, `CEM:`, `RMX & TQC:`) solo aplican a esa línea; `TODOS:` aplica a todas. La planta y
su bloque del cronograma están en la tabla `LN_PLANTAS` de [`LibroNuevo.gs`](LibroNuevo.gs): **RMX - VALLE usa el
bloque de Calisur** (así estaba en el 2.0) y **CEM - NOBSA y GEO - NOBSA** usan el bloque *CEM & GEO - Nobsa* con las
filas de CEM. Para cambiar una regla se cambia el cronograma (poner `-` o la fecha), no la lista de asistencia.

**Pasos (en el editor de Apps Script, con la cuenta dueña; menú Ejecutar)**

1. `libroNuevoCrear`: crea el archivo junto al 2.0 en Drive y lo llena. El enlace queda en el registro de ejecución.
2. `libroNuevoActivarAutomatico`: lo mantiene al día cada `SIGBE_CADA_HORAS` horas (solo copia las pestañas que cambiaron).
3. Mientras no haya corte, **no escribas en esas pestañas del libro nuevo**: cada actualización las vuelve a traer
   del 1.0 y del 2.0. Se marca desde la app (que guarda en el 2.0).
4. `libroNuevoCorte` cuando se decida el cambio: hace una última actualización (si hay un borrado masivo o un error,
   **no** hace el corte) y desde ahí el libro nuevo es el oficial: la app pasa a leer y guardar ahí. La tarea
   automática sigue corriendo para anotar lo que se cambie directamente en el libro y para reorganizar la lista
   de asistencia si cambia el cronograma. Todo el corte se hace con el bloqueo tomado: si alguien guarda en ese
   momento, espera y su cambio queda en el libro nuevo.

Al reorganizar la lista con el cronograma **nunca se borra una marca de asistencia** (si la sesión pasa a "No aplica",
la marca queda y no cuenta; sale en Revisión de datos) ni el texto propio de una persona en la fecha (p. ej. "NO HACÍA
PARTE"). Solo se reorganiza si cambian fechas, "-", filas o la cantidad de personas, no por el estado o las observaciones.

Otras: `libroNuevoActualizar` (traer cambios ya), `libroNuevoActualizarTodo` (todas las pestañas aunque no hayan
cambiado; también sirve para aceptar un borrado que sí era correcto), `libroNuevoEstado`, `libroNuevoDesactivarAutomatico`,
`libroNuevoQuitarCorte` (se niega si ya hay cambios desde la app en el libro nuevo: la siguiente copia del 1.0 y el
2.0 los borraría). Si ya existe un archivo vacío que se quiera usar, pon su URL en la propiedad del script
`LIBRO_NUEVO_ID` y ejecuta `libroNuevoActualizarTodo`.

Mismo seguro que la sincronización: si una pestaña de origen pierde de golpe más del 30 % de sus datos, no se copia y se avisa.

## Instalación y actualización

1. **Proyecto**: [script.google.com](https://script.google.com) → el proyecto SIGBE → reemplaza el contenido de
   `SIGBE.gs`, `LibroNuevo.gs`, `SincronizarBrigadas.gs`, `Index.html` y **`App.html`** (➕ → HTML → nombre `App`)
   (y `appsscript.json` si cambió) → guarda. Al pegar, revisa que el final del archivo quede completo.
2. **Propiedades del script**: `SIGBE_ID_ORIGEN` (URL del 1.0), `SIGBE_ID_DESTINO` (URL del 2.0), `SIGBE_USUARIO`,
   `SIGBE_CLAVE_INICIAL` (se cifra y se borra al primer inicio de sesión).
   `LIBRO_NUEVO_ID` lo pone `libroNuevoCrear`.
3. Comparte el 1.0 y el 2.0 como **editor** con la cuenta que ejecuta el script (`libroNuevoProbarAcceso` lo comprueba).
4. **Publicar**: *Implementar → Administrar implementaciones → ✏️ → Versión: Nueva versión → Implementar* (la URL no cambia).
   La primera vez: *Nueva implementación → Aplicación web*, ejecutar como **Yo**.
5. **Tarea automática**: Configuración → *Activar* (o `libroNuevoActivarAutomatico` en el editor). Si quedó un activador
   viejo llamado `sincronizar`, ahora hace la tarea nueva; el diagnóstico avisa para dejar uno solo.

> El archivo contiene nombres y cédulas: para ver cualquier dato hay que iniciar sesión. Comparte los archivos solo con
> quien los necesita y usa una clave fuerte.

## Seguros contra daños

- Para ver o guardar hay que iniciar sesión; personas por cédula (+ nombre; sin cédula, solo entre quienes tampoco la
  tienen, y la fila desempata homónimos) y columnas por encabezado.
- Un texto que empieza con `=` o `+` se guarda como texto, no como fórmula.
- Las funciones de mantenimiento (`probarCorreo`, `libroNuevoProbarAcceso`, las tareas automáticas) solo las corre la
  cuenta dueña o su activador; no se pueden llamar desde la app publicada.
- Cinco claves erradas bloquean ese usuario 10 minutos (no a los demás).
- Si la casilla cambió desde que se abrió la pantalla, no se pisa y se avisa.
- Cada día la tarea automática guarda una copia completa de los archivos en uso en Drive (*Respaldos Gestion de
  Brigadas 2.0*, 30 días por archivo); si un día no corrió, el primer guardado la hace. Antes de crear un módulo o
  una sesión también. Además está el historial de versiones de Google.
- Si una pestaña de origen pierde de golpe más del 30 % de sus datos, no se copia al libro nuevo y se avisa.
- Las columnas con tipo fijo de las tablas de Google no se fuerzan: se saltan y se avisa.
