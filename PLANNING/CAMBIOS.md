# Informes (generador y visor) en Draco Planning — cambios

Descomprime este zip **encima de la raíz del repositorio** (las rutas ya empiezan por `PLANNING/`).
No hay que tocar `config.js` ni instalar nada: es JavaScript puro como el resto.

## Pendientes
- **Cabeceras de columna corridas con «ID y texto» en filas:** con la jerarquía en «ID y texto» hay dos columnas de etiquetas, pero al crear la tabla desde la definición del .draco (`createFromSpec`) las cabeceras de columna se colocan como si hubiera una sola: quedan una columna a la izquierda y, al guardar, el dato puede grabarse en la columna equivocada (en la simulación, el de B2C fue a «TOTAL»). Comprobar si pasa también en la tabla real.
- **GROUPING SETS repetidos:** en el informe de Ajustes, 206 conjuntos de los que solo 30 son distintos (ya estaba antes del v22); quitarlos ahorraría trabajo a BigQuery sin cambiar el resultado (hay SELECT DISTINCT).
- Modelo de KPIs «Ajustes» del .draco sin TEXTO en BIC_ZCEPGN.
- **Informes con los dos ejes estáticos:** si filas y columnas filtran por atributos con el mismo nombre de dimensiones distintas, la consulta (BASE/TAGGED con ROW_IDS y COLUMN_IDS) podría dar el mismo «ambiguous» que tenían los híbridos. No probado; corregirlo igual si aparece.
- **Tarjetas con etiqueta según el valor:** la etiqueta pequeña de una tarjeta es texto fijo (no admite $$KPI$$ ni cambia de color). Para la conciliación haría falta que dijera «Diferencias»/«Sin diferencias» según el KPI de diferencia y que se pusiera en rojo si no es 0. Los contadores de arriba del panel (Escenarios OK, Con diferencias, Sociedades afectadas) siguen siendo fijos por lo mismo.
- **Minigráfico de KPIs: columna del periodo.** Un KPI que entra en un KPI calculado con minigráfico debería usar la columna de periodo del calculado si él no tiene una propia. Hoy, sin indicarla, es `PERIODO`, que en `bqv_reporting` no existe (allí es `FISCPER`): «Name PERIODO not found inside f». Mientras tanto, poner `FISCPER` en «Columna del periodo en el cubo».
- **Contraer y expandir en tablas con un eje fijo (modo híbrido):** las filas de la jerarquía se pintan como lista con sangría, sin ▾/▸ para plegar nodos.
- **Minigráfico de KPIs: una sola consulta.** Las tendencias se piden con una consulta por KPI, una detrás de otra; juntarlas como los valores (una consulta, una columna por KPI, agrupada por periodo).

## Informes vinculados en Tablas Draco (vuelven a pintarse)
- El vinculado no salía: desde que el motor se regeneró del add-in (#30), para saber dónde está pintado el principal solo cuenta los nombres definidos de tipo «Range», y el `host-bridge` de Planning no daba el tipo en `names.getItemOrNullObject`. Ahora lo da (también en `tools/templates/host-bridge.js`).

## KPIs calculados: SI, comparaciones y ABS
- La fórmula de un KPI calculado admite `SI(condición; sí; no)` (o `IF`), las comparaciones `= <> < > <= >=` (1 si se cumple, 0 si no) y `ABS(x)`. Los argumentos van separados por `;` y los decimales pueden llevar coma (`0,5`).
- Ejemplo: escenarios sin diferencia = `SI(ABS(CONC_DIF_TOTAL) < 0,5; 1; 0) + SI(ABS(CONC_DIF_ORG) < 0,5; 1; 0) + …`. Si algún KPI de la fórmula no tiene valor, el calculado sale vacío.

## Monitor de la función al lanzarla desde un botón
- Con la acción «Ejecutar función» en un botón o una tarjeta, los bloques «Función de Planning» de esa misma función que haya en la página siguen la ejecución en su monitor (consultan el estado cada 3 s y una vez más al terminar). Uso típico: botón «Conciliar» que abre el popup con el monitor y lanza la función.

## Add-in alineado con el motor de Tablas Draco
- `ADDIN/src/js/commands.js` y `reportStore.js` llevan ya los cambios hechos en `PLANNING/tablas-draco`: ramas vacías y ramas que se acaban (modo dinámico e híbrido), icono ▾ y profundidad hasta el último nivel con valor, textos por nivel en jerarquías, columnas con el mismo nombre en híbridos, formato de líneas calculadas y el código que acompaña a un texto (`dracoWithIdPartner`). `tools/sync-addin.py` genera ahora exactamente los mismos `commands.js` y `reportStore.js` que hay en Planning.
- Snowflake: la consulta de ramas vacías usa `SELECT * EXCLUDE (…)` (en BigQuery y Databricks, `EXCEPT`).
- Sube la versión de caché de `commands.js` y `reportStore.js` en `taskpane.html` y `commands.html`.

## Tablas con un eje fijo (híbrido) y jerarquías con ramas que se acaban
- Una sociedad colgada de un nodo con los niveles siguientes vacíos (G99 bajo «Grupo Telefónica») pisaba el total del nodo: «Grupo Telefónica» salía solo con el valor de G99. Ahora el nodo es la suma de todo lo de debajo (se descarta la fila repetida, como ya se hacía en el modo dinámico).
- La profundidad de cada fila se mide hasta el último nivel con valor (no hasta el primero vacío).
- En el informe, la raíz de la jerarquía cuenta para la sangría (antes su primer hijo subía a su altura).
- Una columna calculada sin formato propio (p. ej. «Diferencia») toma el de la medida.

## Bloque «Función de Planning»
- Nuevo bloque en Datos (solo dentro de Draco Planning): la pantalla de una función de Draco ▸ Funciones con sus variables, ▶ Ejecutar y el monitor de la última ejecución (estado, inicio y mensaje de error). Es el mismo bloque y aspecto que «Flujo de carga» (`flowRun` con `src:'fn'`).
- Se lanza sin esperar (`fn.start`) y el monitor sigue `FUNCIONES_RUNS` cada 3 s (`fn.status`). Al terminar bien vuelve a leer tablas, gráficos y KPIs de la página, como al terminar una carga.
- Uso típico: un popup con este bloque, abierto desde un botón o una tarjeta con la acción «Abrir popup».

## KPIs: tendencia solo cuando hace falta
- Un KPI que se usa en un KPI calculado ya no pide su tendencia siempre: solo si ese calculado tiene minigráfico. Antes, en el informe de Ajustes, cada cambio de filtro lanzaba 1 consulta de valores y 16 de tendencia (una tras otra, y fallando por la columna `PERIODO`); ahora, 1.

## Funciones: tipo «Fórmula» (SQL) y acción «Ejecutar función» en los informes
- **Fórmula** (Draco ▸ Funciones ▸ Nueva ▸ Fórmula): una o varias líneas `[MEDIDA, DIMENSIÓN=valor, …] = SELECT …`.
  - Izquierda: medida destino y valores fijos (`ESCENARIO=REAL`, `'texto'` o `@VARIABLE` de la pantalla).
  - El SELECT devuelve el resto de dimensiones del cubo con sus nombres y `VALOR` (o el nombre de la medida). Una dimensión que no está ni a la izquierda ni en el SELECT se graba NULL.
  - `@NOMBRE`: variable de la pantalla (las de tipo número van sin comillas; con varios valores, `('a', 'b')` para `IN @NOMBRE`). `{CUBO}`: el cubo ya sumado.
  - Se graba la diferencia con lo que ya hay (el cubo suma filas): queda igual a VALOR. Lo que el SELECT no devuelve no se toca. Todas las líneas en una transacción de BigQuery: todo o nada.
  - Opción **«Solo insertar»**: graba VALOR tal cual, sumándolo a lo que haya (ejecutarla 3 veces suma 3 veces).
  - `js/function-formula.js` (nuevo); `js/functions.js` (tipo, editor, ejecución).
- **Acción «Ejecutar función de Planning»** en botones, tarjetas y etiquetas del informe: función del proyecto y, para cada variable, un filtro de la barra (lo elegido) o un valor fijo. Se ejecuta con la sesión de quien pulsa (sus permisos de BigQuery), queda en el Monitor de la función y, al terminar, se vuelven a leer las tablas, gráficos y KPIs. `js/informes-funciones.js` (nuevo, operaciones `fn.*`).

## Modelos semánticos del informe en el .draco
- El `.draco` puede llevar los modelos semánticos del informe (los de la barra «Modelos semánticos»): `"semanticModels": [{ "name", "model", "origin"? }]`.
- **Al importar**, antes que nada, se dan de alta en el informe; si ya existe uno con ese nombre y ha cambiado, se actualiza; si es igual, no se toca. Así las tablas de `dracoNew` y los filtros pueden usarlos como cubo.
- **Al exportar** se incluyen los del informe abierto.
- **Corrección:** las tablas de `dracoNew` se crean con el informe abierto como ámbito; antes, en un informe nuevo, no veían sus modelos semánticos («el cubo … no existe en este proyecto»).

## Tarjetas con varias acciones y acción «Filtrar Tablas y KPIs Draco»
- **Tarjetas:** cada tarjeta tiene **Acciones al pulsar la tarjeta**, con la misma ventana que los botones (se ejecutan en orden). Si tiene acciones, al pulsarla se ejecutan ellas y no el enlace. En el JSON: `"actions": [...]` en el elemento de `cards`.
- **Acción nueva «Filtrar Tablas y KPIs Draco»** (botones, tarjetas y etiquetas): cubo, campo, valor y a qué Tablas, Gráficos y KPIs Draco se aplica. Sustituye lo que esos objetos filtren por ese campo (también el filtro de la barra) y se mantiene hasta que otra acción lo cambie; «Todos» lo quita. No se ve en la barra. En el JSON: `{ "t": "filter", "cube", "dim", "attr", "value", "objs": [{ "k": "tc"|"kpi", "id" }] }`.
- Ejemplo: una tarjeta que filtra Escenario = REAL y abre un popup.

## Tablas desde el .draco con dimensiones de la tabla de hechos
- `dracoNew` (tablas que se crean al importar el .draco) no aceptaba filtros ni campos de dimensiones de la tabla de hechos sin atributos (p. ej. `ESCENARIO_DEST.ESCENARIO_DEST`, `ZCMEASURE.ZCMEASURE`): «no es un campo del cubo». Ahora se usan como DIM.DIM, igual que en los KPIs y en el motor.

## Informes híbridos: columnas con el mismo nombre (add-in y web)
- Con líneas estáticas que filtran por un atributo (p. ej. BIC_ZCEPGN.NIVEL_1 = «Total Ingresos» / «TOTAL_INGRESOS_CONSO») y en el eje dinámico otra dimensión con un atributo del mismo nombre (la jerarquía de SOCIEDAD_REP con nivel_1…), BigQuery daba «Column name nivel_1 is ambiguous» (no distingue mayúsculas). Ahora esa columna de las condiciones se llama ATRIBUTO_DIMENSION (NIVEL_1_BIC_ZCEPGN) en la consulta. Sin nombres repetidos, el SQL es el de siempre.
- Cambio en el motor del add-in (`ADDIN/src/js/commands.js`, sube la versión de caché en `taskpane.html` y `commands.html`) y, por tanto, en la copia web (`tablas-draco`).

## Planificar con la jerarquía en modo «Texto»
- Antes, si de una dimensión solo se veía el texto, guardar daba «la tabla solo enseña el texto de …». Ahora se graba con el código que acompaña a ese texto en la misma fila de la consulta (la consulta lo trae aunque no se vea), igual que en «ID y texto». El aviso solo sale si no hay código (no debería pasar).
- Motor: cada dato que se graba lleva también ese código (`dracoWithIdPartner`); al guardar (`planWithoutTexts`) se usa en lugar del texto.

## Jerarquías: icono de expandir y sangría con epígrafes colgados
- Un epígrafe colgado directamente de un nodo con los niveles de en medio vacíos (p. ej. R1000000 bajo «Total Ingresos») ya no sale con el icono ▾ como si tuviera hijos: el motor mide la profundidad hasta el último nivel con valor, no hasta el primer vacío. Por la misma razón, un nodo cuyo único hijo es un epígrafe (p. ej. «Híbrido / Control») ahora sí lleva ▾ y se puede plegar.
- Sangría vista: la raíz de la jerarquía (sin sangría propia) se quedaba fuera del cálculo y todo lo de debajo subía un escalón. Corregido en la página y añadido también al diseñador (`DracoTables.visualIndent`).

## Jerarquías con ramas que se acaban
- Un nodo puede tener a la vez hijos normales y epígrafes colgados directamente con los niveles siguientes vacíos (p. ej. R1000000 bajo «Total Ingresos»). Antes se repetían nodos o los totales cambiaban; ahora cada subtotal descarta la fila cuyo nivel más profundo viene vacío. Se filtra en una consulta exterior con GROUPING como columnas (BigQuery no admitía el HAVING cuando el nivel y su texto son la misma columna).

## Sangría con niveles vacíos
- En el informe, una fila de jerarquía va un escalón por debajo del padre que se ve, aunque haya niveles vacíos por el medio (solo el pintado; el diseñador ya la usa desde el v28; en el add-in, pendiente).

## El diseñador lee el modelo de Planning
- El modelo del cubo se lee de sus dimensiones y jerarquías (con sus textos); el .lkml de GitHub solo si eso falla.
- Al abrir el diseñador se vuelve a leer, para que salga lo cambiado sin recargar la página.

## Texto por nivel en las jerarquías
- En el editor de jerarquías, cada nivel tiene un botón «Tx» para elegir el atributo con su texto, o quitarlo. Se guarda en JERARQUIAS.TEXTOS_JSON.
- Basta con que un nivel tenga texto para poder elegir «ID y texto» en el informe: los demás enseñan su propio valor.
- Al abrir una tabla en el diseñador se usa el modelo actual del cubo, no la copia que se guardó con ella.

## Texto de las dimensiones en el modelo del cubo
- El atributo marcado con 🏷 en la dimensión llega como «Texto» al modelo semántico de las Tablas Draco (antes se perdía).
- Al guardar planificación se graba siempre la clave, aunque la tabla enseñe también el texto. Si solo se ve el texto, no graba y avisa.

## Actualizar al terminar una carga
- Al terminar un flujo lanzado desde el informe, se vuelven a leer sus tablas, gráficos y KPIs si se ha cargado algo, aunque se cierre el popup.
- Una tabla con cambios de planificación sin guardar no se toca hasta guardarlos o descartarlos.
- Los botones usan la letra de la página y el cursor de la mano.

## Popups
- Se abren desde una tarjeta, un botón o una opción del menú, siempre por encima de lo que haya abierto (antes, desde una barra lateral, podían quedar detrás).
- En diseño se abren como ventana al seleccionarlos en la estructura, igual que la barra lateral, y tienen su misma cabecera.

## Flujos de carga sin instalar nada
- Los flujos se ejecutan en el navegador, solo con la sesión de BigQuery (`js/flow-local.js`): sin bucket ni Cloud Run. También desde los informes. Se elige en `js/config.js`, `flowRunnerMode`: `"browser"` (por defecto) o `"cloud"` (como antes).
- Lee CSV, Excel y JSON; admite campo, constante, variable y fórmula, y los filtros. Las medidas sin mapear van a 0.
- Antes de grabar comprueba números, fechas y que los valores existan en sus dimensiones; dice la línea y el motivo. Cada paso graba todas sus filas o ninguna.
- Cada ejecución añade filas. La pestaña debe seguir abierta; no sirve para flujos programados ni ficheros grandes (unos 8 MB de datos).
- El Monitor muestra las filas cargadas en cada paso (antes no salían).

## Guardar repartos grandes
- Al repartir un total en muchas celdas, el motor releía los ejes y repintaba la hoja una vez por celda. Ahora lo hace una sola vez. Se graba exactamente lo mismo.
- Al guardar sale «Guardando…» hasta que los datos están grabados y «Actualizando…» mientras se relee la tabla.

## Un filtro para varios modelos semánticos
- En cada filtro, **También en otros modelos**: modelo y campo equivalente (`"maps": [{cube, dim, attr, pick}]`). Cada tabla, gráfico o KPI marcado usa el campo de su modelo.
- En un KPI sustituye todo lo que ya filtre por esa dimensión. Un nodo de jerarquía se convierte en sus miembros. Si no se puede aplicar, el KPI sale «—» en vez de un número sin filtrar.
- Con varios valores se pueden usar todos o solo el último (`"pick": "last"`), para importes acumulados (YTD).
- **Nombre para los textos** en los filtros: `$$NOMBRE$$` muestra lo elegido.
- KPIs: **Si no hay datos**, mostrar «—» o 0 (`"empty": "0"`).

## Filtro de jerarquía e interruptor
- **Filtro «Jerarquía (árbol, se elige uno)»** (`"type": "tree"`, `"hier"` opcional): árbol con buscador; se elige un nodo o un miembro. Un nodo filtra por todos los miembros que tiene debajo y sustituye el valor fijo que la tabla tenga en ese campo.
- Usa la jerarquía del cubo; si la dimensión no tiene, sus atributos NIVEL_1, NIVEL_2…; si tampoco, sale como lista.
- Con un nodo elegido la tabla se puede ver, pero no grabar: la planificación necesita un miembro.
- **Componente «Interruptor»** (`dracoSwitch`): dos opciones que cambian el valor de un campo en las Tablas, Gráficos, KPIs y variables que se marquen. En un KPI sustituye la condición que ya tenga sobre ese campo. `$$NOMBRE$$` muestra en los textos la opción elegida.
- Cambiar un filtro ya solo recarga lo que le afecta (antes recargaba todas las tablas y descartaba lo no guardado).
- Las dimensiones sin tabla propia ya se pueden usar en filtros.

## KPIs al guardar la planificación
- Al pulsar Guardar, los KPIs pasan a «…» hasta que llega su valor nuevo. Si no se puede guardar, vuelve el que había.
- Se piden en cuanto los datos están grabados, a la vez que se relee la tabla (antes, después de releerla). Operación nueva de la página: `dt.planSaved`.
- Al repintarse la página, la tabla conserva su desplazamiento y no se cierra la celda que se esté escribiendo.

## Filtros de la barra con ID y texto
- Cada filtro tiene **Qué se ve**: ID, Texto o ID y texto. Siempre se filtra (y se graba la planificación) por el ID.
- **Columna del texto**: automática (la del modelo semántico, el atributo descriptivo de la dimensión en Planning o, si solo hay otro atributo, ese) o elegida a mano. Si no hay texto, se ve el ID.
- **Opción «Todos»**: se puede quitar. «Todos» quita el filtro de la barra y queda el valor fijo de la tabla, si lo tiene.
- En el .draco: `"show": "TEXT" | "ID_TEXT"`, `"textAttr"` y `"noAll": "1"`.

## Exportar e importar el informe en .draco
- **Exportar .draco** (nuevo): descarga el informe abierto, tal como está en pantalla, con el mismo JSON que se guarda en el proyecto.
- **Importar .draco** (antes «Abrir archivo»): carga el fichero en el informe abierto. Sigue siendo el mismo informe y no se guarda hasta pulsar Guardar. Se usa el tema del fichero.
- El fichero lleva en `dracoTables` la definición completa de las Tablas Draco del informe (sin el modelo semántico), para poder modificarla.
- Al importar se compara cada tabla con la guardada. Si no ha cambiado, no se toca. Si ha cambiado, se reemplaza **en ese momento**, sin esperar a Guardar, con el mismo identificador. Si no existe, o ha cambiado y es de otro informe, se crea una nueva.
- Antes de reemplazar se comprueban todas. Si algo falla en esa comprobación, no se modifica nada y se muestra el motivo.
- Una tabla compartida (sin informe dueño) cambia en todos los informes que la usan.

## Guardar planificación: un solo clic y registro de tiempos
- **Corrección:** con una celda abierta, el primer clic en Guardar se perdía. Ahora aplica lo escrito y guarda; si el valor no es válido, avisa y no guarda.
- **Registro:** cada guardado deja en la consola del navegador (F12) el tiempo de cada paso y de cada consulta. El último queda en `DracoTables.lastPlanLog`.
- **Más rápido:** guardar hace 2 consultas (grabar y volver a consultar). La definición de la tabla y su modelo se leen al entrar o al recargar, no en cada ejecución. Antes de grabar no se vuelve a consultar el informe: se usa lo que se está viendo, salvo que el guardado anterior fallara o se quedara sin respuesta, o que la tabla se haya ejecutado con otros filtros.
- **Supuesto:** nadie más modifica esas celdas a la vez. Si ocurriera, se sumarían los dos cambios.
- Cambia `informes-herramienta.html` y `js/draco-tables.js` (más versiones).

## Planificación en la tabla: totales editables, +10 y +15%
- **Aspecto:** los nodos y totales ya no llevan el fondo azul de planificable (siguen siendo editables) y sus cifras y títulos van a la derecha. Si los cambios pendientes les afectan, llevan una línea turquesa debajo y su valor se recalcula al momento.
- **Qué se puede escribir:** un número (sustituye), `+10` (suma), `+-10` (resta), `+15%` / `-15%` (sube o baja). `-10` es el valor −10.
- **Reparto:** lo escrito en un total o nodo baja a su detalle: en proporción si algún hijo tiene valor (los vacíos se quedan vacíos) y, si no, a partes iguales entre los hijos, nivel a nivel. El total queda exacto al céntimo. Un nodo contraído se despliega solo. Las medidas que no se suman no se reparten.
- **Guardado:** solo se graban celdas de detalle, localizadas por sus miembros. Antes, escribir en un nodo o en TOTAL grababa una línea con ese texto como si fuera un miembro.
- **Corrección:** desplegar o contraer con cambios sin guardar los dejaba en otra fila.
- Cambia `informes-herramienta.html`, `js/draco-tables.js`, `tools/sync-addin.py`, `tools/templates/engine-api.js`, `tools/templates/host-bridge.js` y `tablas-draco/` (regenerado). `ADDIN/src` no cambia.

## Tarjetas con hipervínculo
- Las cifras, los KPIs Draco y las tarjetas pueden llevar a una sección, una barra lateral, un popup (`target`) o una dirección web (`url`, en otra pestaña).
- Con enlace, al pasar el ratón se marca el contorno con el color principal y sale la mano. También funciona con el teclado.

## Nuevo componente de estructura: Barra lateral
- Panel que sale por la derecha o la izquierda. Se trabaja como una sección (título, subtítulo, columnas y cualquier objeto) y tiene tamaño (cinco medidas o ancho exacto en px) y lado.
- En la página está oculta. La muestra una opción del menú, un botón, un enlace o la acción «Abrir / cerrar popup o barra lateral»; la página de fondo no se mueve. Se cierra con la X, Esc o pulsando fuera.
- Al diseñar también está oculta: aparece al seleccionar en la estructura la barra o cualquier elemento suyo.
- En el JSON es una sección con `"popup":true, "drawer":true, "side":"right|left", "size":"sm|md|lg|xl|half", "width"?`. No sale en PDF ni PowerPoint, igual que los popups.
- **Correcciones del Popup:** el botón «Popup» de la paleta no añadía nada; cerrar un popup ya no devuelve la página arriba; y los filtros que solo afectan a un popup o barra lateral ahora se ven siempre (antes nunca).

## Corrección: enlaces en la vista previa y menú oculto al diseñar
- Los enlaces a secciones (menú, logo, botones y pie) cargaban la herramienta dentro del marco de la vista previa en vez de ir a la sección. Ahora se desplazan a ella con JavaScript.
- El menú desaparecía por debajo de un ancho fijo, y al diseñar las barras laterales dejan la página más estrecha. Ahora se mide el hueco real: primero se compacta y, si no cabe, sale un botón ☰ con las opciones (en todos los perfiles, también en móvil).

## Menú: logo por URL, opciones enlazadas a secciones y estilo «Claro amplio»
- **Corrección:** el panel del Menú editaba `nav.items`, una lista que la página no pintaba, y por eso no salían las opciones del `.draco` (`nav.links`). Ahora panel y página usan `nav.links`. Si un informe solo tenía `nav.items`, pasan a `nav.links` al editarlo.
- **Logo:** el campo Icono pasa a ser **Logo (URL de la imagen)** (`nav.logo`, https o `data:image`). Si la imagen no carga se ve la marca de siempre. `nav.name:false` oculta el nombre junto al logo. Con la marca «Empresa · Aplicación», el logo sustituye a la empresa.
- **Opciones:** nombre, «Lleva a la sección», subir, bajar, quitar y añadir. «Sin enlace» deja la opción como texto. Al borrar una sección, las opciones que llevaban a ella quedan sin enlace. Si varias llevan a la misma sección, solo se marca una.
- **Estilo del perfil, valores nuevos:** `nav:"wide"`, `hero:"compact"`, `kpi:"soft"`, `tabs:"line"` y `titles:"brand"`. Los perfiles con `nav:"black"` ya se pueden importar.
- Cambia `informes-herramienta.html` (más versiones en `generador.html`, `visor.html`, `generador-app.js`, `visor-app.js`).

## Marca Orange
Nuevo perfil de marca **Orange** (corporativo.orange.es): menú negro con enlaces blancos en negrita, naranja #FF7900 como único color de marca, fondo blanco, textos en negro, Helvetica y esquinas rectas. Para el menú negro se añade la opción de estilo `nav:"black"`. Cambia solo `informes-herramienta.html`.

## Rediseño del editor: estructura y propiedades (solo estético)
- **Estructura (paleta):** Menú, Sección, Fila, Pestañas y Pie. Cabecera, Preguntas y Llamada a la acción pasan a ser **tipos de sección**; Menú sale desactivado (ya existe) y Fila no hace nada por ahora.
- **Página:** título, tipografía y «aprovechar la pantalla»; sin botón del menú, exportación ni «añadir sección».
- **Menú:** marca, icono (sin efecto), opciones de menú (añadir, quitar, nombre; no enlazadas a las secciones) y botones (acción + Exportar).
- **Sección:** selector de tipo (Cabecera, Contenido, Canvas —sin efecto—, Preguntas frecuentes, Llamada a la acción), Fondo, Distribución, Reparto, Espaciado y Notas del orador. Al cambiar de tipo se conservan etiqueta, título y subtítulo, se pide confirmación si dejan de verse elementos y se guardan en `_prev` (no viaja en el HTML exportado) para poder volver.
- **Etiqueta, Título, Subtítulo y Botón:** cada uno con su panel. Un clic en el título, la etiqueta o el subtítulo dentro de la página abre su panel; en la barra superior, el del Menú.
- **Pestañas:** título y lista de pestañas (añadir, quitar, nombre); cada pestaña con Nombre, Distribución, Reparto, Espaciado (se aplica en la página) y Notas del orador (se usan en las diapositivas de esa pestaña).
- Cambia solo `informes-herramienta.html` (más versiones en `generador.html`, `visor.html`, `generador-app.js`, `visor-app.js`).

## Corrección: al guardar una tabla Draco daba «Unclosed string literal»
El SQL generado por el addin lleva saltos de línea y BigQuery no admite saltos de línea reales dentro de un texto entre comillas simples. Ahora los textos del `INSERT`/`UPDATE` de `TABLAS_DRACO` se escriben con los saltos escapados (`\n`), que entienden BigQuery y Snowflake, y vuelven a ser saltos al leerlos. El mismo fallo afectaba al guardado de **informes** cuando su descripción tenía varias líneas: también corregido en `js/informes.js`. Cambia `js/draco-tables.js`, `js/informes.js` (y la versión en `generador.html` / `visor.html`).

## Ajuste: espaciado de la tabla multidimensional
Ahora tiene el mismo espaciado que la tabla normal, en Planning y en el informe: misma altura de fila (25 px en Planning, 45,4 px en el informe), mismo relleno de celda y mismo tamaño de texto; las etiquetas de fila van centradas y con el tamaño del texto normal (antes 30 px / 43,4 px y etiquetas de 14 px). Cambia `css/app.css` e `informes-herramienta.html` (más los números de versión de los html y de `generador-app.js` / `visor-app.js`).

## Corrección: Tablas Draco no dejaba elegir modelo semántico
El modelo de un cubo solo se leía del `.lkml` de GitHub. Ahora, si no existe o falla (y siempre con Snowflake, que no genera `.lkml`), se reconstruye desde el propio cubo en la base de datos. El diseñador muestra un aviso persistente con el motivo cuando un modelo no carga (y reintenta al volver a elegirlo) y avisa si el proyecto no tiene cubos. Además, las páginas de `tablas-draco/` llevan ahora número de versión en sus scripts (caché). Cambia `js/draco-tables.js`, `js/draco-table-designer.js`, `css/draco-tables.css`, `generador.html`, `visor.html` y `tablas-draco/` (regenerado con `python3 tools/sync-addin.py`).

## Ajuste: tabla multidimensional
Sin cabeceras de nombre de campo (esquina, fila de campos de Filas y título del Valor): solo los valores de Filas y Columnas; el nombre del campo queda como tooltip. Las celdas siguen el tipo de la columna del bloque **Valor** (si su ayuda de búsqueda es Checkbox, todas son checkbox; las cabeceras nunca llevan campos de entrada). En la validación de un campo ya no se muestra el texto de ayuda de «Completar con todos los valores». Cambia `js/table-updates.js`, `css/app.css` e `informes-herramienta.html` (más los números de versión de los html y de `generador-app.js` / `visor-app.js`).

## Novedad: Tablas Draco (informes tipo tabla dinámica del addin)
Nuevo componente **Tabla Draco** en el generador de informes. En *Propiedades*, el botón **Diseñador del informe** abre un pseudo-Excel solo para diseñar (rejilla de solo lectura + el taskpane del addin con todas sus opciones). Se guarda la definición y el **SQL ya generado** en la tabla nueva `TABLAS_DRACO`; el visor ejecuta ese SQL sin regenerarlo y dibuja el resultado con los estilos del libro (con +/- de jerarquías). Si el cubo cambia después, avisa de «SQL desfasado».
- **Archivos nuevos:** `PLANNING/js/draco-tables.js`, `PLANNING/js/draco-table-designer.js`, `PLANNING/css/draco-tables.css`, `PLANNING/tablas-draco/` (GENERADO: motor y diseñador del addin; no editar), `tools/sync-addin.py` y `tools/templates/` (generan la carpeta anterior desde `ADDIN/src`: `python3 tools/sync-addin.py`).
- **Archivos tuyos modificados:** `js/schema.js` (tabla `TABLAS_DRACO`), `js/informes.js` (la crea con las demás), `generador.html`, `visor.html`, `js/generador-app.js`, `js/visor-app.js`, `informes-herramienta.html`, `README.md`.
- **Pendiente / no probado:** BigQuery y Snowflake reales (solo mi simulador); escritura de planificación (oculta); los informes **estáticos/asimétricos NO están soportados** (el diseñador oculta su interruptor); modelos de Power BI.

## Novedad de esta versión: editor con barras laterales
`PLANNING/informes-herramienta.html` incluye ahora una barra izquierda (**Componentes** en iconos + **Estructura** en árbol con filas y columnas) y la barra derecha de **Propiedades**; las dos se contraen y expanden. Se arrastra y suelta en el árbol (reordenar, mover bloques entre secciones, soltar componentes de la paleta). Dentro de Draco se abre directamente en modo diseño. Ver README §7quater.

## Novedad: enlace directo «solo el informe»
`visor.html?informe_id=<id>` abre ahora el informe SIN barras (ni la de Draco, ni el selector de proyecto, ni la lista), con un botón discreto abajo a la derecha: ⛶ pantalla completa del navegador (Esc para salir) y ☰ volver al visor con lista. `&lista=1` abre el visor normal; en el visor, *⛶ Completo* y *🔗 Enlace* (copia la dirección limpia). Cambia solo `visor.html`, `js/visor-app.js` y `css/informes.css`.

## Novedad: «Actualizar tabla» dentro de un informe
Nuevo componente junto a *Tabla* (solo dentro de Draco). En *Propiedades* eliges una **vista de Actualización de tablas** del proyecto y rellenas **sus variables**; en el informe se muestra una rejilla editable con los estilos del libro y el mismo comportamiento que la pantalla de Actualización de tablas (filtro/orden, añadir/eliminar, pegar de Excel, desplegables y búsqueda con texto, importar/exportar, claves y obligatorios, grabar con resumen).

- **Archivo nuevo:** `PLANNING/js/informes-datos.js` (atiende las peticiones del informe con la sesión del usuario, reutilizando `TableUpdates`).
- **Cambios en generador.html / visor.html / sus controladores:** cargan `table-updates.js`, la librería XLSX y `informes-datos.js`, y enrutan las peticiones.
- **Seguridad:** el informe nunca envía SQL, tabla ni filtro; Draco los recalcula desde la definición guardada, dentro del proyecto activo.
- **Diferencias con la pantalla original:** variables fijadas al diseñar; sin variables de tipo archivo; sin redimensionar columnas; CSV importados como texto (la original convierte `2026-01` en fecha); importación emparejada por la clave completa; si el INSERT falla al grabar se intenta restaurar los datos; tope de 50.000 filas. Grabar sigue siendo «borrar el subconjunto filtrado y reinsertar», sin transacción, como la original.
- **En diapositivas, PDF y PowerPoint** el bloque se sustituye por una nota.

## Archivos nuevos (8)
| Archivo | Para qué |
|---|---|
| `PLANNING/generador.html` + `js/generador-app.js` | Diseñar informes. Sesión y selector de proyecto como `task.html`; ejecuta las operaciones de la herramienta con la sesión del usuario |
| `PLANNING/visor.html` + `js/visor-app.js` | Lista del proyecto (buscador, favoritos) y apertura de informes; enlace directo `visor.html?informe_id=<id>` |
| `PLANNING/js/informes-datos.js` | Actualización de tablas dentro de un informe |
| `PLANNING/js/informes.js` | Acceso a datos (`INFORMES`, `INFORMES_FAVORITOS`) vía `Provider` (BigQuery y Snowflake) |
| `PLANNING/css/informes.css` | Estilos con los tokens de `theme.css` |
| `PLANNING/informes-herramienta.html` | La herramienta de informes (un solo archivo autocontenido) |

## Archivos modificados (4) — ver `CAMBIOS.diff`
- `js/schema.js`: +2 DDL (`INFORMES`, `INFORMES_FAVORITOS`) y los dos nombres en `TABLES`.
- `app.html`: dos iconos en la barra superior (Generador, Visor) y `?v=` de `schema.js`.
- `task.html`: solo el `?v=` de `schema.js` (para que se carguen las tablas nuevas).
- `README.md`: sección 7quater y lista de archivos.

## Tablas nuevas en DRACO_CONTROL (clave por proyecto)
- `INFORMES`: INFORME_ID, **PROYECTO_ID**, NOMBRE, DESCRIPCION, SPEC_JSON, USUARIO, FECHA_CREACION, FECHA_MODIFICACION
- `INFORMES_FAVORITOS`: **PROYECTO_ID**, INFORME_ID, USUARIO, FECHA_ALTA

Se crean con el bootstrap del siguiente inicio de sesión, y además `Informes` las garantiza la primera
vez que se usan en cada pestaña (por si alguien tiene una sesión viva al desplegar).

## Qué se ha comprobado y qué NO
Comprobado (navegador real, 244 comprobaciones automáticas nuevas (más la regresión anterior de la herramienta) contra un BigQuery SIMULADO sobre SQLite que
interpreta el SQL con el escapado de BigQuery): guardar/sobrescribir/guardar como/abrir/eliminar, nombre
único por proyecto, aislamiento entre proyectos, favoritos por usuario, límite de 500 KB, sesión caducada
con reintento, enlace directo entre proyectos, caracteres difíciles (comillas, barras, saltos de línea, emoji),
contenido hostil, y que la página generada no puede leer el token de `localStorage`.

**NO comprobado**: contra un BigQuery real, ni contra Snowflake (el SQL es el mismo para ambos salvo la
conversión de fechas y `SESSION_USER()`/`CURRENT_USER()`), ni el despliegue en vuestro hosting.
Primera prueba recomendada: iniciar sesión, abrir `generador.html`, cargar el ejemplo, Guardar, y mirar la fila
en `DRACO_CONTROL.INFORMES`.

## Límites conocidos
- Sin roles: quien tenga acceso a `DRACO_CONTROL` ve y edita los informes del proyecto.
- Un solo diseñador por informe: guardar sobrescribe (no hay versiones ni control de edición simultánea).
- El puente para abrir tablas/SQL desde un informe existe pero responde "no disponible" (siguiente fase).
- Los `.js` de la raíz de `PLANNING` son copias antiguas de los de `js/` (varios difieren); la app carga los de `js/`.
