# Protocolo de colaboración

El componente web admite dos modos de colaboración excluyentes: pasos de ProseMirror ordenados por una autoridad, y la fusión opcional con Yjs a través de una `CollabSession` propiedad de la aplicación. Ambos usan el mismo editor y los seis adaptadores de framework. El host se encarga del transporte, la autenticación, la persistencia y el momento de la exportación.

## Demo en vivo: dos ventanas, cualquier framework

Una sesión es simplemente un nombre. Los dos paneles de abajo son aplicaciones de demo independientes, compiladas con adaptadores de framework distintos (React y Vue), que se unen a la sesión `docs-collab`: el primer panel abre el documento de ejemplo y aloja la sesión; el segundo se une por nombre y recibe el documento, cada edición y el cursor de la otra persona. Escriba en cualquiera de los dos paneles.

<iframe
	src="/ooxml/docx/demo/?sample=1&room=docs-collab&name=Ada"
	title="Anfitrión de la sesión de docx-viewer (React)"
	loading="lazy"
	style="width: 100%; height: 640px; border: 1px solid var(--vp-c-divider); border-radius: 8px"
></iframe>

<iframe
	src="/ooxml/docx/demo-vue/?room=docs-collab&name=Grace"
	title="Invitado de la sesión de docx-viewer (Vue)"
	loading="lazy"
	style="width: 100%; height: 640px; border: 1px solid var(--vp-c-divider); border-radius: 8px; margin-top: 1rem"
></iframe>

### Combine dos frameworks cualesquiera

Todas las demos aceptan `?room=<session>`. La ventana que además pide `sample=1` aloja la sesión; cualquier otra ventana con el mismo `room` se une a ella, con el framework con el que se haya compilado. La [demo en vivo](/#live-demo) de la página de inicio tiene un selector de framework para cada ventana, y en dos pestañas puede abrir, por ejemplo, `/demo-angular/?sample=1&room=my-room` y `/demo-svelte/?room=my-room`.

### Cómo lo hace la demo y por qué solo funciona en un mismo navegador

El protocolo del editor es independiente del transporte, así que la demo aporta el transporte: un `BroadcastChannel` con el nombre de la sesión. La ventana anfitriona ejecuta la autoridad de referencia en memoria (`createCollaborationAuthority`), ordena los lotes de pasos de todos y difunde los aceptados; un invitado parte del documento inicial del anfitrión y reproduce los lotes aceptados, por lo que el framework de cada ventana no importa. Un `BroadcastChannel` conecta ventanas, pestañas y marcos de un mismo perfil de navegador y nada más, la sesión termina cuando se cierra su ventana anfitriona y no se persiste nada. Para personas en máquinas distintas, su aplicación debe proporcionar el transporte, la autoridad, la identidad y el almacenamiento (vea más abajo).

También hay una [demo de una sola página](/demo/collaboration.html){target="_self"} con dos editores en la misma página y un botón **Pause delivery** para probar ediciones concurrentes; añada `?guest=vue` para ejecutar su segundo editor en otro framework.

## Qué se admite y qué no

| Admitido                                                                                                    | No admitido                                                                                                           |
| ----------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------- |
| Lotes de pasos de ProseMirror ordenados y validados a través de una autoridad                               | Un servidor alojado, la red, la autenticación o la persistencia (corresponden al host)                                |
| Fusión de texto y formato con Yjs, cursores relativos, hilos de comentarios y deshacer local                | Edición concurrente de un mismo estilo; fusión de una misma nota, encabezado o pie de página con una versión anterior |
| Notas, encabezados, pies de página, configuración de página, saltos de sección y listas nuevas, uno por uno | Combinar, dividir, mover y distribuir celdas; combinación de correspondencia, temas y tablas de referencia            |
| Una autoridad de referencia en memoria para pruebas y la demo local                                         |                                                                                                                       |

## Modo Yjs {#yjs-mode}

Cargue el mismo paquete DOCX de origen en cada editor, incluidos sus medios, estilos,
comentarios, notas y partes opacas. El host proporciona un `documentId` estable para
ese paquete y designa exactamente a un creador de la sala. Este identificador es un
contrato del host, no un token de autenticación ni una suma de comprobación automática
del paquete.

```ts
import { createCollabSession, transportProvider } from 'ooxml-core/collab';

const session = createCollabSession({
	roomId,
	provider: transportProvider({ transport }), // Application-owned transport
	user: { name: 'Ada', role: 'collaborator' },
});
if (!session.synced) {
	await new Promise<void>((resolve) => {
		const off = session.on('synced', (synced) => {
			if (synced) {
				off();
				resolve();
			}
		});
	});
}
editor.startYjsCollaboration(session, {
	documentId: sourcePackageId,
	initializeIfEmpty: designatedCreator,
});
editor.publishPresence({ name: 'Ada', color: '#2563eb' });
```

Espere a la sincronización inicial real con el proveedor, en lugar de al periodo de
gracia de la puerta de escritura, antes de unirse. El creador inicializa una sala
vacía; los demás participantes adoptan el cuerpo existente y los atributos de página y
sección en lugar de sobrescribirlos con una instantánea local. Un ID de documento o un
formato de sala que no coincidan rechazan la unión.

Cuando la unión lanza una excepción, por este o por cualquier otro motivo, el editor no está en ninguna sala y tiene el documento que tenía, con su historial de deshacer: puede volver a unirse o abrir otro documento. La sala queda entonces como estaba, o tiene el documento completo de su creador, cuyo siguiente intento se une a él. Unirse sustituye el documento que estaba abierto. A quien lo había cambiado se le [avisa](#notices) en ese momento, pero el editor no conserva los cambios: un host que quiera ofrecer una copia consulta `dirty` y llama a `save()` antes de unirse. Qué cuenta como cambio:

- Se comparan el texto y su aspecto, las imágenes y tablas, la configuración y el color de página, los encabezados, pies y notas al pie, si el Control de cambios está activado, los comentarios con sus autores y si están resueltos, y las listas por sus niveles, sean cuales sean sus números.
- No se compara lo que la unión no sustituye, como las propiedades del documento, la combinación de correspondencia y el catálogo de estilos.
- No se avisa cuando el documento está como se abrió o se guardó por última vez, tampoco después de un cambio que se deshizo, ni cuando la sala dice lo mismo. El contenido que el host o el asistente introduce con `replaceContent` es un cambio.
- Para una sala que se abandonó, el documento cuenta como estaba entonces, si la sala tiene todo lo que se escribió y borró en él hasta ese momento. Lo que se escribió o borró fuera del alcance de la sala, y nunca llegó allí, se avisa, salvo que el documento se guardara después de abandonarla.
- Los documentos se comparan enteros. Si la sala tiene el mismo cambio y más, se avisa aunque no se pierda nada. Ocurre lo mismo cuando ambos registraron el mismo cambio con control de cambios, pues cada uno tiene su autor y su hora.

`stopCollaboration()` siempre abandona la sala; si ya no se puede leer el contenido de la sala, un `document-error` lo indica y el documento mostrado permanece.
Una sesión de autoridad y una sesión
Yjs no pueden controlar un mismo editor al mismo tiempo.

El esquema de Word compartido actual inicializa salas `word-yjs-v3`. Cada propiedad
directa modelada de una imagen, referencia de nota, marcador de campo o salto tiene un
atributo independiente sobre su base de propiedades importada. Los cambios concurrentes
en propiedades distintas se fusionan, incluida la eliminación de propiedades; el
deshacer local conserva los cambios del otro autor. Los conflictos sobre una misma
propiedad siguen el orden de Yjs. El historial de formato sigue teniendo una instantánea
y un autor previos por fragmento; la atribución completa de revisiones concurrentes de
varios autores sigue sin terminar.

Esto cambia la compatibilidad de las salas: el visor actualizado rechaza las salas v1 y
v2, y los clientes antiguos rechazan las salas v3. Los consumidores del núcleo que usan
esquemas heredados todavía pueden usar salas v1/v2 equivalentes, solo con creación de
comentarios de texto. Para actualizar una sala persistida, exporte su DOCX actual con el
cliente antiguo correspondiente, cargue ese paquete en los clientes actualizados y deje
que el creador designado inicialice una sala v3 nueva y vacía. Mantenga a todos los
participantes en el esquema correspondiente. El adaptador no reescribe una sala en
directo ni migra automáticamente la persistencia del proveedor.

El modo Yjs usa el enlace estable de Yjs 13, `y-prosemirror` 1.3.7. Los atributos del
documento raíz tienen una asignación independiente porque el enlace no los sincroniza.
El texto, el formato y las marcas de revisión con seguimiento viajan por el fragmento
del cuerpo. Las partes de imagen PNG, JPEG, GIF, BMP y SVG recién insertadas usan el
enrutamiento de recursos compartido del núcleo con cargas binarias sin procesar; los
nombres son únicos por cliente y las partes son inmutables. Los bytes de las imágenes
siguen disponibles para deshacer/rehacer y para las exportaciones tras detener la
colaboración. Los recursos del paquete existente permanecen en el origen cargado que
corresponde a cada editor. El host sigue controlando la sincronización de la
exportación y la persistencia de la sala; esto no coordina guardados simultáneos ni
demuestra una exportación sin pérdidas.

El ajuste de registro de Control de cambios también viaja mediante las transacciones del
documento. Al alternarlo se actualiza a los demás participantes, participa en el
deshacer/rehacer local y se exporta como `w:trackRevisions`. Al unirse a una sala
compatible que carece de este ajuste se conserva el valor del paquete cargado hasta que
un participante lo cambie. Las marcas de revisión conservan el nombre del autor de la
edición y la marca de tiempo UTC de la transacción que la registró. Los demás
participantes conservan esos valores en lugar de reatribuir las ediciones remotas; los
nombres y relojes aportados por el cliente no autentican la autoría ni la hora.

Ctrl/Cmd+Z y el deshacer de la cinta usan el historial local de Yjs. La edición
ordinaria también mantiene los registros y anclas de los hilos en transacciones que se
pueden deshacer; las instantáneas locales de hilos se excluyen de los atributos del
documento Yjs. Tras detener Yjs, sus hilos actuales pasan a ser la instantánea del
historial ordinario. El historial sobrevive al desacoplado y al remontaje del editor;
las vistas desconectadas adoptan los cambios al remontarse. La conciencia (awareness)
usa posiciones relativas para asignar el cursor y la selección, con la interfaz de
cursores ya localizada. `publishPresence` actualiza el perfil de awareness y devuelve
`null` en modo Yjs; `leavePresence` borra el cursor. El proveedor transporta la
awareness directamente, por lo que `presence-send` y `receivePresence` siguen siendo
API del modo de autoridad.

`reconnectCollaboration()` reinicia el proveedor de Yjs conservando el documento
compartido. `resyncCollaboration()` solicita un intercambio de estado y devuelve
`false` cuando el proveedor no puede hacerlo. El host también puede usar
`session.connect()`, `disconnect()`, `peers()`, las suscripciones de estado,
sincronización y error, y `destroy()`. `stopCollaboration()` desacopla el enlace de Word
y conserva su contenido actual y los nuevos recursos de imagen, también mientras está
desmontado; no destruye la sesión que pertenece al host. Destruya esa sesión cuando el
host abandone la sala.

Los editores de solo lectura y los roles de visor reciben las actualizaciones remotas
pero bloquean las escrituras locales en el documento. Los roles de cliente son
orientativos: aplique también la autorización en el servidor o en el proveedor. Un arranque completo del paquete sigue sin terminar.

### Encabezados, pies de página, configuración de página y tablas {#headers-footers-page-setup-and-tables}

Ambos modos comparten los encabezados, pies de página y la configuración de página entrada por entrada: el texto de cada encabezado o pie, cuál muestra cada sección, cada salto de sección y cada ajuste de una sección. El tamaño y la orientación de página cuentan como un solo ajuste, y también la numeración de líneas. Los cambios en entradas distintas se conservan todos. De dos cambios simultáneos en la misma entrada queda uno, el mismo para todos, salvo en el texto de un encabezado, pie o nota: lo que varias personas escriben a la vez en uno se une letra por letra, con el formato y las celdas de tabla, como en el cuerpo. Un encabezado que usan varias secciones tiene un solo texto en todas. Una parte nueva de encabezado o pie recibe un nombre aleatorio (`word/header1839201746.xml`), de modo que las partes creadas a la vez no se mezclan. Deshacer solo revierte los cambios propios: de un párrafo nuevo en una nota o encabezado, lo que otros escribieron en él permanece. Cuando una persona cambia las filas o columnas de una tabla de un encabezado, pie o nota mientras otra escribe en ella, se conservan ambas cosas; de dos que cambian sus filas a la vez, queda la disposición de una, y el texto de las celdas nuevas de la otra está en la última celda. Un encabezado, pie o nota abierto sigue abierto y muestra lo que un coautor cambió en él.

En una tabla sin celdas combinadas se pueden añadir y eliminar filas y columnas mientras otros también editan, incluso en el mismo lugar a la vez. Solo se insertan o quitan sus propias celdas, así que lo que un coautor escribe en las demás permanece. Una fila que una persona añade mientras otra añade o elimina una columna recibe la celda que le falta, o pierde la vacía que le sobra: de ello se ocupa el editor de quien añadió la fila en cuanto tiene ambos cambios. Si ese editor ya no está, la fila queda con una celda de menos o de más, algo que el archivo puede contener. Lo que un coautor escribe en ese momento en una fila, columna o tabla que alguien elimina se elimina con ella, como en un párrafo del cuerpo, y deshacer la eliminación devuelve lo que veía quien eliminó. Deshacer una fila o columna añadida quita el texto que otros escribieron en ella. Con el Control de cambios activado, una fila añadida o eliminada y una columna añadida se registran como en un documento de una sola persona. Cuando dos personas eliminan cada una una de las dos últimas columnas, la tabla queda sin celdas: el archivo se guarda sin ella, y deshacer cualquiera de los dos cambios devuelve esa columna.

Combinar, dividir y mover celdas siguen desactivados, con su motivo, igual que los comandos de filas y columnas de una tabla con celdas combinadas. Combinar mueve texto de una celda a otra, y lo que un coautor escribiera mientras tanto en la primera se perdería. Dividir deja celdas de distinto ancho, cuyas filas y columnas ya no encajan cuando dos personas las cambian a la vez.

Un editor de una versión anterior en la misma sesión tiene cada encabezado, pie y nota completos. Lo que se escriba allí mientras él escribe en el mismo puede conservar solo una versión, como antes; lo que escriba después de tener el texto de los demás se conserva, y todos ven lo mismo.

### Listas {#lists}

En una sala Yjs, una lista creada con un pegado, con los botones de lista, al escribir `1. ` o con un bloque de creación se comparte con su definición: todos ven sus números o viñetas y pueden guardarla. Cada una de estas listas tiene un id elegido al azar entre 2^30 y 2^31 - 1 (se vuelve a elegir mientras la sala o el archivo abierto ya lo tengan), de modo que dos personas que empiezan listas a la vez obtienen dos listas. La lista conserva ese id mientras el documento esté abierto: en el texto, las notas, los encabezados, pies y cuadros de texto, en el formato con control de cambios, al deshacer y en lo que se copia y pega dentro de la sala.

Un archivo tiene en cambio números pequeños. Guardar, la exportación a PDF, `documentModel` y `document-change` dan a estas listas los números siguientes a los del archivo abierto, en el orden de sus ids. Así los archivos de todos los que tienen las mismas listas tienen los mismos números. Una lista que no se pudo compartir solo está en el archivo de su creador y desplaza allí los números; y cuando una sala tiene más de 4000 (los editores no ponen más de eso, salvo que hayan estado separados), quién tiene cuáles depende de lo que les llegó primero. Un número puede ser otro en el archivo siguiente cuando alguien añade una lista entretanto. Una lista de ese modelo también indica su id, como `roomId` en `numberingCatalog.nums`. Déjelo al cambiar el modelo y devuélvalo con `applyDocumentModel` después de la sesión: la lista continúa como la misma. Un host que guarde por sí mismo un modelo así usa el `LoadedDocument` que abrió la sesión, no el de un archivo guardado entretanto: allí la misma lista puede tener otro número, y el guardado rechaza un modelo que cambie una definición de su archivo.

Todos en una sala abren el mismo archivo o reciben el mismo `documentModel`. Un archivo guardado durante la sesión no es el mismo: le faltan las imágenes eliminadas hasta entonces, y si una vuelve con Deshacer, quien abrió ese archivo para unirse no puede guardar. Las listas que tiene entonces no se envían y conservan sus números. Una lista que el creador de la sala haya hecho desde entonces llega a los demás. Quien se une a una sala adopta sus listas: una lista hecha antes de unirse que no está en el documento abierto se omite, al igual que el texto para el que se hizo. Un bloque de creación hecho con ese texto deja fuera su lista al insertarse, y el editor indica que falta algo. A quien crea una lista que no se puede compartir, porque la sala tiene el máximo de listas o la lista es demasiado grande, se le [avisa](#notices). También a los demás, que ven esos párrafos sin números ni viñetas y en cuyos archivos no están en ninguna lista.

Lo mismo vale para cualquier párrafo cuya lista nadie definió. Se guarda con el número 0, que no es ninguna lista, porque otra lista podría recibir su número en el archivo. Solo lo que el propio archivo abierto nombra sin definición se guarda como estaba, y ninguna lista de la sala recibe ese número. La única excepción es un archivo que la versión 3.0.0 guardó desde esta sala: lo que nombra es una lista que la sala define, y se muestra y guarda como tal. Al pegar texto se omite una lista no definida aquí, también cuando se cortó del mismo documento. Un párrafo arrastrado dentro del cuerpo, o dentro de un encabezado, pie o nota, permanece en su lista.

Una definición no cambia una vez que está en la sala: una entrada de los datos compartidos (`docx:lists`) lleva toda la definición en su clave. Eliminar una entrada, cosa que ningún editor hace, no cambia nada para quienes tienen la lista. Quien se une después no ve números ni viñetas en esos párrafos y los guarda como párrafos sin lista. Un editor defectuoso o malintencionado puede dar una segunda definición para un id, igual que dos personas que estuvieron separadas y sacaron el mismo, con una probabilidad de una entre mil millones. Todos los editores usan entonces la que tiene la clave que se ordena primero, también los que se unan después, y no se cambia ningún párrafo. Si esa entrada se elimina de nuevo, quienes estaban la conservan y quienes se unan después obtienen la otra.

Las versiones de `ooxml-core` hasta la 3.0.0 no conocen las listas compartidas, pero pueden estar en la misma sala. Quien usa una de ellas ve las listas de los demás como párrafos sin números ni viñetas. Un archivo que guarde nombra esas listas por sus ids largos, sin definición; los ids caben en un entero de 32 bits con signo. Una lista que cree tiene un número pequeño y una definición solo en su editor: los demás no ven números ni viñetas allí y guardan los párrafos sin lista. Para las listas de una sala, todos necesitan la versión actual.

Cada título sigue la lista elegida para él por última vez, para todos. Los títulos que una lista nueva no numera conservan la que tenían, así que dos títulos pueden tener dos listas. Cuando dos personas eligen listas para los mismos títulos a la vez, una de las dos gana para todos. Un estilo de lista, como Lista con números, conserva la primera lista que recibió.

Una viñeta de imagen llega a los demás como el carácter que la acompaña. Deshacer la lista deja su definición en la sala. Una definición del editor de un coautor se comprueba (campos conocidos, dentro de los límites, como máximo 2000 listas) y se omite cuando no lo es. En el modo de pasos con autoridad las definiciones no se comparten: una lista creada allí solo muestra su marcador en el editor que la creó. Los demás guardan sus párrafos sin lista, o en una lista propia con el mismo número.

### Párrafos movidos {#moved-paragraphs}

Un párrafo arrastrado en una sala Yjs se quita y se vuelve a poner, como al cortar y pegar. Lo que otros escriben a la vez en los párrafos de alrededor permanece donde lo escribieron. Lo que escriben en el propio párrafo arrastrado antes de que les llegue el movimiento se pierde. Un párrafo que dos personas mueven a la vez queda dos veces, entero. Uno que alguien mueve mientras otro lo elimina permanece, en su nuevo lugar. Ordenar recoloca la mayoría de los párrafos seleccionados, así que cuenta como moverlos; subir o bajar un título en la vista Esquema mueve la parte con menos párrafos de las dos que cambian de lugar. Una copia deja su origen como está, se ponga donde se ponga. En una celda de tabla, un párrafo arrastrado sigue escribiéndose como un cambio del texto en su lugar, así que dos personas que lo hagan a la vez pueden mezclar letras de dos párrafos.

### Avisos {#notices}

Cuando algo en un documento compartido no es lo que una persona esperaría, el editor lo dice en una barra bajo la cinta y lanza `document-warning`. El evento es cancelable: `event.preventDefault()` evita la barra, para un host que muestre el texto por sí mismo. Estos son los avisos, según las constantes que `ooxml-core/collab` exporta para su texto en inglés:

| Constante                   | Se dice a                                                                                          | Cuándo                                                                                                      |
| --------------------------- | -------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------- |
| `LEFT_OUT_MESSAGE`          | Todos aquellos cuyo editor omitió contenido de un coautor                                          | Una vez por sesión, y una más cuando el archivo se guarda sin él                                            |
| `DRAWINGS_AS_TEXT_MESSAGE`  | Quien guarda un archivo que no puede contener un dibujo de un coautor                              | Una vez por archivo                                                                                         |
| `LIST_NOT_SHARED_MESSAGE`   | Quien creó una lista que no se puede compartir                                                     | Una vez por sesión                                                                                          |
| `LIST_NOT_RECEIVED_MESSAGE` | Los demás, que tienen párrafos en una lista sin su definición                                      | Una vez por sesión, tras 10 a 20 segundos en una sala accesible. Una que llega tarde no genera aviso        |
| `CHANGES_REPLACED_MESSAGE`  | Quien se une con cambios que el documento de la sala no tiene; qué cuenta está [arriba](#yjs-mode) | De inmediato al unirse, también cuando un creador lo intenta de nuevo y se une a la sala del primer intento |

El detalle del evento es el texto en el idioma del editor; un guardado puede decir los dos primeros en un solo evento. Para actuar ante uno de ellos:

```ts
import { CHANGES_REPLACED_MESSAGE } from 'ooxml-core/collab';
import { translateCollabText } from 'ooxml-core/i18n';

editor.addEventListener('document-warning', (event) => {
	if (event.detail !== translateCollabText(CHANGES_REPLACED_MESSAGE, editor.locale)) return;
	event.preventDefault();
	offerEarlierVersion(event.detail); // Yours.
});
```

### Valores que se comprueban {#values-that-are-checked}

Lo que envía el editor de un coautor se comprueba, en el cuerpo igual que en una nota, encabezado, pie o configuración de página. Un valor que el documento no puede contener se omite del modelo y, con él, de lo que usted guarda o imprime, y el editor [lo indica](#notices). El valor en sí permanece en el documento compartido. Los temas, estilos, ajustes de combinación de correspondencia y la configuración de página se comprueban igual: lo que no sea un color, fuente, formato o ajuste queda como el documento lo tenía antes, un salto de sección que termina en una tabla se omite, y un documento siempre conserva una sección. Un encabezado o pie cuya parte tiene un nombre que ninguna parte de un archivo puede tener, o que tiene otra parte, se guarda con un nombre libre junto con su texto. Una imagen cuyos datos nunca llegan se guarda como su texto.

La forma, el cuadro de texto y el aspecto de un dibujo también se comprueban antes de que la página los dibuje. Un dibujo se dibuja sin un relleno, línea, efecto, trazado o miembro de grupo que no se pueda leer; una imagen, sin un borde, efecto, recorte, contorno o giro que no se pueda leer; y WordArt heredado, sin un texto más largo de lo que un archivo puede contener. Un dibujo cuya forma no es una forma no se dibuja ni se guarda, ni tampoco la tinta sin trazos. Los datos de un gráfico y de SmartArt no se comprueban campo por campo: si fueran a detener un guardado, el dibujo se escribe como su texto.

Los editores de una versión anterior pueden permanecer en la sala, pero solo conocen estas listas enteras. Lo que ese editor cambie en una sustituye la lista completa tal como la vio por última vez: un cambio que otra persona hizo a la vez en otra entrada puede perderse. Use una sola versión en una sala para conservar ambos.

Las salas Yjs nuevas también comparten anclas de comentarios, respuestas, resolución y
eliminación a través del panel de revisión existente. El creador inicializa los
comentarios cargados. Cada comentario tiene atributos de texto independientes, rangos
relativos al elemento y un registro; las respuestas concurrentes conservan sus propios
ID. La resolución usa el orden de conflictos de los mapas de Yjs. Eliminar un comentario
raíz oculta sus respuestas, incluidas las escritas concurrentemente sin conexión.
Deshacer restaura el comentario raíz junto con su ancla y muestra las respuestas que
sobrevivieron; el deshacer de cada autor conserva las operaciones de los demás. La
exportación toma una instantánea de los últimos hilos compartidos incluso con el editor
desacoplado.

Las salas V3 llevan una capacidad de comentarios `inline-relative-v1` en su mapa de
identidades de Word. Las imágenes, saltos, referencias de nota y marcadores de campo
conservan anclas independientes ante adiciones y eliminaciones concurrentes, ediciones
del texto contiguo y deshacer local. Las anclas importadas inicializan estos rangos
cuando se crea una sala nueva. Comentar el resultado o el marcador de un campo complejo
equilibrado abarca el campo completo, igual que el comportamiento nativo de Word
registrado. Las salas heredadas equivalentes conservan su capacidad `independent-v1`
solo de texto.
Las salas compatibles que no la tienen conservan sus comentarios cargados y desactivan
la edición de comentarios. Cree una sala nueva a partir de una instantánea guardada
canónica para actualizar; no cambie la capacidad en una sala en directo. El modo de
pasos con autoridad no sincroniza los metadatos de los comentarios, por lo que su
edición de comentarios permanece desactivada. Estos comportamientos del cliente no proporcionan autorización en el servidor, persistencia duradera, notificaciones ni asignación de tareas. Una mención (`customization.people`) es el nombre de la persona en el comentario, con un vínculo a su dirección de correo donde el host la proporcione: no se notifica a nadie.

Pruebe la [demo Yjs de dos pares](/demo/collaboration.html?mode=yjs){target="_self"}.
Sus acciones Pause delivery, Reconnect providers y Resync providers ejercitan la
recuperación en memoria. No ofrece red de producción ni almacenamiento duradero.

## La propiedad `collaboration`

Para el caso habitual, `<docx-editor>` acepta el mismo contrato de integración declarativo que los editores de Excel, PowerPoint y Visio (`CollaborationOptions` en `ooxml-core/collab`; los alias de Word son `DocxCollaborationOptions` y `DocxCollaborationState`). Es una capa fina sobre el modo Yjs descrito arriba, de modo que no tiene que crear una sesión, esperarla ni elegir un `documentId`:

```ts
editor.collaboration = {
	roomId: 'q3-report',
	serverUrl: 'wss://example.com/collab',
	user: { name: 'Ada' },
	intent: 'create',
};
editor.addEventListener('collaboration-change', (event) => render(event.detail)); // { active, roomId, status, synced, people }
editor.collaboration = null; // or editor.stopCollaboration()
```

- El transporte es el primero de `session` (la suya, que el editor nunca destruye), `provider`, `serverUrl`; si no, un BroadcastChannel entre pestañas de un mismo navegador. Una sesión que abre el propio editor se destruye al salir.
- `user.name` toma por defecto `reviewAuthor`; un `user.role` de `viewer` bloquea las ediciones locales (de forma orientativa, como arriba).
- `collaborationState` y `collaboration-change` informan de cualquier enlace Yjs, incluido uno iniciado con `startYjsCollaboration`. `reconnectCollaboration()` reinicia la conexión. Los fallos llegan como `document-error`.
- `stopCollaboration()` sin argumento también borra la propiedad. El argumento `discardPending` del modo de autoridad no cambia.
- Al cargar o reemplazar el documento, el editor sale primero de la sala y se vuelve a unir después (la API imperativa sigue lanzando "Stop collaboration before replacing the document."). La unión espera a que haya un documento montado y no se esté cargando.

Límites honestos:

- El nombre de la sala es el `documentId` de Word. Nada comprueba que todas las ventanas hayan cargado el mismo paquete de origen; eso sigue siendo su contrato.
- **Dos creadores compiten.** Con el valor por defecto `intent: 'create'`, una ventana inicializa una sala vacía. Si varias ventanas abren una sala vacía a la vez, cada una la inicializa y la sala acaba con ambos cuerpos. Dé `create` a exactamente una ventana e `intent: 'join'` a las demás; esta nunca inicializa y notifica `document-error` si la sala sigue vacía tras sincronizar.
- Un creador espera el primer intercambio con la sala o a que se abra la puerta de escritura (unos segundos) cuando está solo en una malla sin servidor; en ese segundo caso inicializa sin haber visto la sala, de modo que un servidor lento cuyo contenido llega después se inicializa dos veces. Use un servidor o `join` cuando eso importe.
- Tras salir y volver a unirse en torno a una carga, una `session` propiedad del host conserva el contenido anterior de la sala, que prevalece sobre el documento recién cargado; una sesión propiedad del editor empieza de nuevo.
- La capa Yjs no añade autorización en el servidor ni persistencia.

## Cargar la colaboración solo al compartir un documento {#loading-collaboration-only-when-a-document-is-shared}

La colaboración requiere Yjs, y-prosemirror, `prosemirror-collab` y `ooxml-core/collab`. `ooxml-ui/docx` los carga junto con el editor, por lo que `startCollaboration` y `startYjsCollaboration` están disponibles de inmediato. Para cargarlos solo al compartir, importe el mismo `<docx-editor>` desde `ooxml-ui/docx/editor`.

```ts
import { prepareDocxCollaboration, registerDocxEditor } from 'ooxml-ui/docx/editor';

registerDocxEditor();
// ... más tarde, al compartir:
await prepareDocxCollaboration();
editor.startYjsCollaboration(session, { documentId: sourcePackageId });
```

La propiedad `collaboration` carga el código antes de unirse a la sala. El primer evento `collaboration-change` llega después de la carga. Si llama a `startCollaboration` o `startYjsCollaboration` desde la entrada ligera antes de que termine `prepareDocxCollaboration()`, se produce un error. Consulte [`ooxml-core/collab/light`](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/collab.md) para ver qué funciones se cargan sin Yjs.

## Protocolo

El componente web expone `startCollaboration`, `getPendingCollaboration`, `receiveCollaboration` y `stopCollaboration`. Los hosts pueden usar `createCollaborationAuthority(model, options)` para crear la autoridad de referencia en memoria con el mismo esquema y la misma conversión de modelo que el editor.

## Flujo del cliente y del host

Todos los participantes que editan el mismo documento usan el mismo `sessionId`; cada encarnación del editor usa un `clientId` único. Reutilizar un ID de cliente puede hacer que los demás confundan los pasos de otro con confirmaciones. Todos los participantes deben usar el mismo esquema y el mismo documento inicial. Para unirse a una autoridad existente, inicialice el cliente con su versión actual y su documento canónico:

```ts
const client = new CollaborationClient({ sessionId, clientId, version: currentVersion });
const state = EditorState.create({ doc: canonicalDoc, plugins: [history(), client.plugin] });
```

Para el elemento personalizado, llame a `editor.startCollaboration({ sessionId, clientId, version })` después de cargar la instantánea del modelo correspondiente. Mantenga montado cada receptor mientras participe: `receiveCollaboration` se aplica a través de la vista del editor en directo. Escuche `collaboration-send`; envíe cada `StepBatch` a la autoridad y entregue el lote aceptado a cada editor con `receiveCollaboration(batch)`. Los rechazos como `stale`, `out-of-order` o `wrong-session` deben activar una recuperación a nivel del host en lugar de descartarse en silencio.

Tras las transacciones locales, llame a `client.createPendingBatch(state)`. Devuelve `null` cuando no hay pasos sin confirmar y, en caso contrario, un sobre inmutable. Siga reintentando exactamente ese sobre hasta que la autoridad lo acepte; no inicie otra solicitud mientras esté en curso. El método devuelve el mismo sobre hasta que se reciba su lote aceptado correspondiente, o hasta que nada de él tenga ya sitio en el documento: una autoridad rechaza un lote cuyo texto se escribió todo dentro de algo que otra persona eliminó (`rebase-conflict`), y una vez recibida esa eliminación el cliente sigue con lo escrito desde entonces. De un lote que solo perdió una parte, la autoridad confirma el resto.

El host envía el sobre a su autoridad y retransmite el `batch` aceptado a todos los participantes, incluido el remitente. La `version` de un lote aceptado es la versión de la autoridad inmediatamente anterior a los pasos del lote. Los participantes pasan el sobre a `client.receive(state, batch)`. Con `applied`, despache la transacción devuelta por la vía habitual de actualización de estado del editor. Así las actualizaciones ordinarias del modelo, los eventos de estado y el comportamiento de guardado también se ejecutan con los cambios remotos. Aplicar lotes remotos no consulta el ajuste de solo lectura de la vista; ese ajuste solo bloquea las ediciones locales.

Retransmita cada paso tal como está. Un paso que establece los comentarios, notas, encabezados o pies de página contiene la lista completa, un campo `own` que nombra las entradas que cambió y un campo `from` con el texto que tenían antes esas notas, encabezados y pies. Los editores necesitan `own` para recuperar lo que la lista de otro autor, escrita al mismo tiempo, dejó fuera, y `from` para unir lo que dos autores escribieron en un mismo texto. Una autoridad que reconstruya los pasos debe conservar ambos (`CollaborationAuthority` lo hace). Sin ellos, los cambios que se cruzan aún pueden perderse.

El protocolo acepta como máximo 500 pasos y 1.000.000 de caracteres JSON serializados por lote. `createPendingBatch` envía más que eso, tras mucho tiempo sin conexión, en varios lotes, uno tras otro; un solo paso que por sí mismo sea más largo no se puede enviar. La `CollaborationAuthority` de referencia es una implementación en memoria de ordenación y rebase. Acepta solicitudes de la versión actual y asigna las solicitudes obsoletas a través de los pasos aceptados intermedios. Su historial predeterminado conserva 2000 pasos y almacena en caché 5000 confirmaciones de solicitudes para los reintentos. Una solicitud obsoleta anterior al historial retenido se rechaza; una versión futura se rechaza por estar fuera de orden. El cliente recuerda los últimos 1000 ID de lotes recibidos para ignorar duplicados. Los hosts deben ofrecer una puesta al día o recargar desde su instantánea canónica tras un hueco, una versión caducada o un lote sobredimensionado rechazado.

## Presencia

`PresenceClient` ofrece un canal transitorio independiente para los nombres, colores, cursores y selecciones de los participantes. No usa ni modifica el flujo de pasos del documento. Añada su `.plugin` junto al complemento de colaboración. `publish(state, { name, color })` devuelve un mensaje para el transporte del host, o `null` mientras los pasos locales del documento sigan pendientes de confirmación. `leave(state)` devuelve un mensaje de retirada. Tras recibir un mensaje, despache la transacción de `receive(state, message)` cuando su estado sea `applied`; ignore `duplicate` y recupere el estado ante `stale`, `out-of-order` o `wrong-session` según la política del host.

Los mensajes de presencia llevan el ID de sesión compartido, el ID de cliente del remitente, la versión de colaboración confirmada y una secuencia monótonamente creciente por remitente. Retransmita los mensajes en orden y vuelva a publicar tras la confirmación de una edición; las posiciones se definen respecto a la versión confirmada del mensaje. El complemento asigna los cursores y selecciones existentes a través de las transacciones posteriores del documento, incluidas las ediciones recibidas mientras el editor está en solo lectura. Acepta nombres de hasta 80 caracteres imprimibles, colores de `PRESENCE_PALETTE` y como máximo 100 participantes visibles. Los hosts deben limitar la frecuencia y hacer caducar a los participantes desconectados en su capa de transporte. La presencia no se persiste, no se autentica y no se incluye en la exportación a DOCX.

## Identidades estables

Para el elemento personalizado compartido, la presencia se activa con `startCollaboration`:

```ts
import { PRESENCE_PALETTE } from 'docx-vanilla-viewer';

editor.addEventListener('presence-send', (event) => {
	transport.sendPresence(event.detail); // Application-owned transport
});
editor.publishPresence({ name: 'Ada', color: PRESENCE_PALETTE[0] });
// Incoming messages: editor.receivePresence(message)
// Explicit departure: editor.leavePresence()
```

El elemento vuelve a publicar su perfil almacenado tras los cambios de selección y las
confirmaciones de edición. Devuelve `out-of-order` para las posiciones de selección
entrantes mientras haya ediciones locales pendientes; el host puede solicitar presencia
actualizada tras la sincronización. Los mensajes de salida no contienen posiciones y
pueden retirar a un participante en una versión distinta del documento, aplicando aun así
las comprobaciones de sesión y de secuencia del remitente.

Los ID de párrafos y tablas son contenido del documento y viajan en los pasos de ProseMirror. Para las transacciones locales, use `repairCollaborativeDocumentIds(state, clientId, idGenerator)` en lugar del asistente de reparación de ID no colaborativo. Cree `idGenerator` una sola vez con `createCollaborationIdGenerator(clientId)` y reutilícelo durante toda la vida de ese editor; así se evita reutilizar ID tras una eliminación y se acotan por espacio de nombres los ID de tablas, celdas y párrafos insertados localmente. El host debe asignar un ID de cliente distinto a cada encarnación activa del editor; el ID de sesión y el ID de cliente son identificadores del protocolo, no credenciales.

`stopCollaboration()` exige que las ediciones pendientes estén confirmadas. Si el host las abandona a propósito, llame a `stopCollaboration(true)` para descartar explícitamente la cola de transporte local. La desconexión o el desmontaje no deben tratarse como una confirmación; conserve la instantánea y la versión canónicas, y reanude o recupere según la política de transporte del host.

## Responsabilidades y límites de la autoridad

El host de la aplicación se encarga del transporte, la autenticación y la autorización, el almacenamiento duradero, la distribución de instantáneas, la identidad de los clientes, la política de reconexión y el momento de la exportación. La autoridad en memoria es útil para pruebas y para una demo local, no como servidor multiproceso ni de producción. La exportación a DOCX debe usar un modelo canónico suficientemente sincronizado si la aplicación necesita una semántica de guardado compartido; esta biblioteca no coordina bloqueos de archivo ni exportaciones simultáneas. Un host que guarde un modelo que él mismo construyó a partir de `CollaborationAuthority.doc` o `WordYjsCollaboration` lo pasa primero por `withOwnMarkup(model, ownMarkup(startingModel))` de `ooxml-core/docx/ui`, como hace el editor: el marcado que el guardado copia tal cual solo permanece donde lo tenía el documento inicial. Así, quien se une a un documento que su host creó con Comparar guarda como su texto los SmartArt y objetos desconocidos que trajo la comparación, y una ecuación que contiene más que una fórmula, como un vínculo, como su texto; el archivo del propio host los conserva. Los participantes remotos solo reciben pasos de ProseMirror admitidos por el esquema, y la autoridad valida esos pasos antes de aceptarlos. De los comandos estructurales de tablas, durante la colaboración solo funciona añadir una fila, porque los demás sustituyen la tabla en bloque; harán falta transacciones granulares a nivel de celda para activarlos con seguridad.

Los vínculos admitidos de imágenes en línea, saltos y referencias de nota se transportan
mediante atributos de fragmento, por lo que importarlos o editarlos no depende de marcas
de elemento que Yjs descarta. El cuadro de diálogo Vínculo lee y edita esos destinos
mediante los mismos comandos del núcleo que los vínculos de texto ordinarios. El cambio
de destino y la eliminación se sincronizan y admiten deshacer local por autor; los
medios de imagen compartidos siguen disponibles en las exportaciones a DOCX. Los
vínculos de ecuaciones y la atribución de revisiones de hipervínculos quedan fuera de
esta compatibilidad.
