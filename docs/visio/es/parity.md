# Registro de capacidades de Visio {#visio-capability-ledger}

## Listas ordenadas {#ordered-lists}

Insertar > Container ofrece Horizontal list y Vertical list para formas ordinarias de nivel superior.
Ordena la selección a lo largo del eje de la lista, centra los elementos respecto al eje y añade
separaciones de un cuarto de pulgada. Los movimientos y el nuevo marco forman un único paso de
deshacer. Una lista se mueve con sus miembros. Soltar una forma dentro o fuera actualiza las relaciones
ordenadas y los vínculos inversos. Lock Container impide cambios de pertenencia. El arrastre libre sigue
dejando los elementos donde se soltaron. Las listas restringidas por categoría y las listas de carriles o fases
quedan fuera del editor de listas ordinario.

Visio 16 abrió los ejemplos de tres rectángulos de `edit-ordered-list.test.ts`.
`ContainerProperties.GetListMembers()` informó 1, 2, 3 para la dirección 0 y 3, 2, 1 para
la dirección 2. Ambas tenían `User.msvSDListSpacing` de 0.25 pulgadas y `MemberOfContainers` de 4 en
cada elemento. Sus `Relationships` usaban `DEPENDSON` de tipo 2 en la lista y 5 en cada elemento.
Para las mismas formas en un contenedor simple, `GetMemberShapes` devolvió 1, 2, 3 y Visio
informó los tipos 1 y 4 respectivamente. La galería, deshacer, rehacer y la reapertura del archivo están cubiertos
por `e2e/visio/diagram-parts.spec.ts`.

## Límites de párrafo del texto sin formato en VSD antiguos {#legacy-vsd-plain-text-paragraph-boundaries}

Visio nativo guarda un salto de línea estructural al final del texto de forma binario no vacío.
La vista previa oculta ese marcador, pero conserva los saltos finales deliberados, los saltos iniciales,
las tabulaciones y los espacios. Guardar en un VSD aparte una edición de texto permitida de la misma longitud
conserva el marcador original y sigue rechazando texto obsoleto o cambios en sus caracteres de control.
El archivo original no se modifica.

Genere las entradas nativas de prueba con
`scripts/office/visio/record-visio-vsd-text.ps1` y luego defina
`VISIO_NATIVE_VSD_TEXT_DIR` con ese directorio de salida. Esta comprobación no cubre los
campos de texto de archivos antiguos ni los caracteres de control sin resolver.

## Edit Master en formas agrupadas {#edit-master-in-grouped-shapes}

Edit Master puede apuntar a un grupo o a una forma individual del Document Stencil de un dibujo o de un
archivo de plantilla editable. El `shapeId` de `edit-document-master`
nombra una forma del maestro. El editor sigue la ruta `MasterShape` correspondiente
en cada página para actualizar el formato heredado y conserva las invalidaciones locales.
Se niega a reescribir una parte de maestro compartida por otras entradas. Los cambios de ancho y alto
se aplican al grupo en su conjunto. El cambio de tamaño de miembros individuales, el dibujo de
geometría en el maestro y las comparaciones de reapertura nativa siguen abiertos.

## Saturación y luminosidad RGB acotadas de ShapeSheet {#bounded-shapesheet-rgb-saturation-and-luminosity}

[SAT](https://learn.microsoft.com/en-us/office/client-developer/visio/sat-function)
y [LUM](https://learn.microsoft.com/en-us/office/client-developer/visio/lum-function)
devuelven valores nativos de 0 a 240 para una expresión RGB explícita con canales
enteros de 0 a 255. Una edición de forma actualiza los resultados numéricos sin cambiar
las fórmulas ni la paleta del documento. Las referencias a la paleta, la entrada HSL y las
coerciones de color arbitrarias siguen sin admitirse.

## Formatos de longitud acotados de FORMATEX en ShapeSheet {#bounded-shapesheet-formatex-length-pictures}

Las fórmulas de ShapeSheet pueden usar [FORMATEX](https://learn.microsoft.com/en-us/office/client-developer/visio/formatex-function)
dentro de consumidores de texto como STRSAME y FIND. Los formatos numéricos simples con ceros de relleno,
como 0.00 y #,##0.00, admiten los literales in, inch, cm, mm, ft y m. Indique ambas
unidades al convertir un número simple (por ejemplo, 5.5 cm a 0.18 ft), o solo un
destino para una longitud que ya tiene unidad. Cambiar el tamaño de la forma actualiza
las cachés dependientes sin cambiar las fórmulas.

El editor no adivina unidades de visualización ausentes, conversiones regionales, formatos de
porcentaje, sufijos de unidad localizados, formatos de calendario ni operandos de texto.

## Ecuaciones de Word incrustadas, revisadas frente a Visio 16, 2026-11-26 {#embedded-word-equations-checked-against-visio-16-2026-11-26}

Visio 16 desactivó `DoCmd(1646)` (`visCmdMSOInsertEquation`). `InsertObject` rechazó los
ProgID `Equation.3` y `Equation.DSMT4`. `InsertFromFile` incrustó un documento de Word con Office
Math como una forma `ForeignType="Object"`. La página remite a un DOCX en `visio/embeddings` y el
paquete tiene una relación EMF en caché aparte. El visor dibuja una vista previa de solo lectura del Office
Math a partir de ese DOCX y conserva la incrustación completa, sus relaciones y su EMF cuando se
edita el dibujo. La vista previa cubre las ecuaciones dentro de los límites configurados. El diseño de página de Word,
las cargas útiles de ecuaciones heredadas, la edición de ecuaciones y la inserción nativa de ecuaciones siguen abiertos.
Visio 16 volvió a abrir el dibujo exportado mediante COM con el objeto OLE intacto y la nueva
posición horizontal conservada.
[Comandos de Visio](https://learn.microsoft.com/en-us/office/vba/visio/concepts/docmd-docmd-commands)
[ForeignData](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/c5a5df0c-02e6-4e72-9042-d5766f614cf5)

## Pegado del organigrama, Shape Data y cambio de tamaño, revisados frente a Visio 16, 2026-10-31 {#org-chart-glue-shape-data-and-resize-checked-against-visio-16-2026-10-31}

- **Forma del pegado.** Un organigrama generado por el núcleo (la plantilla Organization Chart) se abrió en
  Visio 16 mediante COM. Visio lee nuestras filas `ToCell="Connections.X4"` / `Connections.X1` con
  `ToPart` 103 / 100 como `Connections.Bottom.X` / `Connections.Top.X` (sus propios nombres para las
  filas Connection de los maestros Belt: Top, Left, Right, Bottom, Float), cada conector conserva ambos
  extremos en esos puntos, y mover una posición mediante COM (PinX + 1.5) mantiene la línea en el
  punto Top con EndX/EndY siguiéndola. Por eso la forma numerada se escribe sin cambios. El intercambio
  de Belt ahora también lee la forma con nombre (`Connections.Bottom.X`) cuando un organigrama la
  registra así.
- **La promoción lleva todos los Shape Data.** `visioOrgSwapMaster` copia cada fila Prop de la
  posición (etiqueta, indicador, tipo, formato, valor, oculto) al Manager Belt, no solo las cinco
  filas del organigrama. Solo las filas de duración y moneda (tipos 6 y 7), que el editor no puede escribir,
  se dejan a las del propio maestro.
- **PinY del marco de la foto.** La diferencia de 0.0035 in señalada el 2026-10-31 no se reprodujo: un
  Position Belt redimensionado a 2 x 1.2, 1.8 x 1.0, 2.4 x 1.5 y 1.625 x 1.1 in tiene los mismos
  PinX, PinY, Width y Height en sus dos subformas directas que los que da Visio 16 tras el mismo
  cambio de tamaño mediante COM (iguales a 8 dígitos; el PinY del marco es 0.6338172572 a 2 x 1.2). Una
  prueba unitaria fija ese valor. La cifra anterior probablemente venía de un organigrama cuyo grosor de línea
  estaba en caché de otra manera; no hizo falta cambiar ninguna fórmula.
- **Un Manager que pierde a su último subordinado: sin cambios.** Los maestros Belt de Visio llevan
  `User.ShapeType` (Executive 0, Manager 1, Position 2), `User.HasSubordinates` (un simple 0)
  y `User.msvReplaceClass = "visOrgChart"`, de modo que el tipo lo cambia el reemplazo del complemento de
  organigramas, no una fórmula, y el complemento no se ejecuta en una aplicación COM invisible
  (`Addons` lista Organization Chart, pero ningún comando para Subordinate o Delete es
  accesible sin la interfaz). Nada de lo observado indica si Visio revierte un Manager Belt ni
  qué hace con una forma pegada bajo un Position Belt, así que no se implementa ninguna de las dos cosas.

## Alineación de tabulaciones y el editor de Tabulaciones, revisado frente a Visio 16, 2026-10-31 {#tab-stop-alignment-and-the-tabs-editor-checked-against-visio-16-2026-10-31}

Medido en Visio 16 (instalado, mediante COM): formas cuyas filas Tabs se inyectaron en el XML de la página
(los pares `Position<n>`/`Alignment<n>` de la entrada siguiente), abiertas, y con la página exportada con
`Page.Export` a SVG, cuyos desplazamientos `dx` dan las posiciones del texto (Calibri 12 pt, margen izquierdo 0).
Los códigos de alineación son 0 izquierda, 1 centro, 2 derecha y 3 decimal: un 12.50 tras una tabulación quedó centrado
(`dx` 4.281em), terminando (3.142em) o con su punto (4.408em) en la tabulación de 1 in, y en 0 empezaba
allí (5.421em). Una tabulación decimal sobre texto sin punto decimal termina el texto en la tabulación,
igual que una tabulación derecha. Sin tabulaciones, estas avanzan hasta el siguiente múltiplo de 0.5 in; pasada la última
tabulación continúan los mismos pasos de 0.5 in desde ella; una tabulación siempre se mueve a una posición estrictamente a la derecha
del texto anterior; el texto que no cabe antes de una tabulación derecha sigue directamente al texto previo.
Las tabulaciones se miden desde el borde izquierdo del bloque de texto dentro del margen (un margen de 0.25 in desplazó
la tabulación con él). En un párrafo centrado o alineado a la derecha la línea se compone desde su propio inicio
y luego toda la línea se mueve a su ancla, de modo que las tabulaciones se miden desde ese inicio.

Visio 16 ignoró la alineación de una fila Tabs que contenía un único par Position/Alignment en el
XML inyectado (la tabulación funcionó como izquierda y la fila guardada de nuevo contenía el valor de alineación como segunda
posición); con un segundo par, incluso uno `0`/`0`, se respetaron todos los códigos. Por eso el editor
escribe siempre al menos dos pares, rellenados con el par 0/0 que el propio Visio añade al volver a guardar.

Cambios: `visioTabStarts` ya manejaba las cuatro alineaciones y ahora tiene pruebas unitarias construidas con
estas posiciones (`tab-stops-visio.test.ts`); el renderizador (y la exportación a PDF, que dibuja sus
filas) ahora compone con tabulaciones las líneas centradas y alineadas a la derecha en lugar de mantener una sola serie. La
pestaña Tabs del cuadro de diálogo Text escribe las tabulaciones (`tabStops` en `format-text`, una lista como
`36, 108 center, 180 decimal` en puntos), cubierta por `edit-text-tabs.test.ts` y
`e2e/visio/text-tab-stops.spec.ts`. Los campos del cuadro de diálogo están solo en inglés, como los demás
campos del diálogo hoy.

Las líneas justificadas y distribuidas con tabulaciones, y las de derecha a izquierda, se admiten desde 2026-12-28
(`mixed-direction-native.test.ts`). Sigue abierto:
las tabulaciones se miden desde el margen del bloque de texto, no desde la sangría izquierda de un párrafo (sin comprobar);
el editor escribe la fila Tabs 0 para toda la forma, de modo que un texto con marcadores `tp` que apuntan a otras
filas Tabs conserva esas filas; la lista acortada pone a cero los pares sobrantes en lugar de quitar celdas;
se desconoce el archivo que escribiría el propio Visio para una sola tabulación.

## Gráficos de datos como maestros de gráficos de datos de Visio, 2026-10-31 (oleada 6) {#data-graphics-as-visio-data-graphic-masters-2026-10-31-wave-6}

**Cómo se obtuvo la muestra.** La oleada 5 no pudo enlazar un gráfico mediante `Visio.InvisibleApp`.
`Visio.Application` con `Visible = $false` lo enlaza, pero solo para una forma vinculada a una fila de datos: vincular una forma a un conjunto de registros (`DataRecordsets.AddFromXML` con una cadena XML de ADO,
luego `Shape.LinkToData`), abrir una plantilla de formas con `Documents.OpenEx(DVCALL_U.VSSX, 64)` y asignar
`Shape.DataGraphic = Masters.ItemU("Data Table 1")`. Visio construyó entonces su propio gráfico para las
columnas (`Data - Test`, una barra de progreso y un conjunto de iconos Flags) y lo guardó; al leer
`Shape.DataGraphic` de vuelta devuelve su nombre. La estructura que guardó Visio (registrada en el scratchpad, sin
confirmar): el propietario sigue siendo la forma 1 pero pasa a ser `Type="Group"` con su propia geometría y texto
conservados (`DisplayMode` 1 lo dibuja detrás de los miembros); su sección User gana
`visDGDisplayFormat` (`F="USE({UniqueID of the graphic})"`), `msvLayoutIncludeSubshapes` y
`visDGDefaultPos`; sus Controls ganan `msvDGPosition`; la página gana una capa `Data Graphic` y
`User.msvDGCalloutGap`; la hoja del documento gana `User.msvLastAppliedDataGraphic`. Cada llamada
es una instancia hija del maestro de llamada cuyo `Prop.msvCalloutField` es una fórmula sobre la fila Shape Data del propietario
(`Sheet.1!Prop._VisDM_Sales`), cuyo `visDGDefaultPos` es un punto PNT y cuyo
pin es una fórmula de ese punto y del tamaño del propietario. El gráfico en sí es un maestro oculto de
tipo 2 cuya hoja de página contiene `visDGNextItemID` y `msvDGCalloutGap` y cuyas formas enumeran los
elementos (`visDGUseMaster` = `USE("Progress bar")`, `visDGField0` = `{Sales}`). Los únicos archivos distribuidos
con instancias de gráficos de datos son las plantillas de estilo PivotDiagram (PBASLN, PCRTSK, PCSHFL,
PRSAVL, PRSSTS, PTSKST y SOCIAL_DISTANCING); ninguna muestra ni otra plantilla tiene una.

**Qué se escribe (`data-graphic-masters.ts`, `data-graphic-instance.ts`,
`edit-data-graphic.ts`).** Una nueva edición `set-data-graphic` hace que el gráfico de una forma local sea exactamente una
lista de elementos (texto, barra o icono sobre una fila de Shape Data, con una posición y un intervalo); una lista vacía
lo quita. Añade los maestros de llamada propios de este paquete, creados como los maestros CFF de la oleada 5:
los nombres de Visio (`Text callout`, `Data bar 1`, `Status icons`), sus celdas `msvCalloutType`,
`msvCalloutField` y `visDG*`, y formas dibujadas aquí (un campo de texto con borde, un marco con un
segundo trazado tan ancho como la proporción del intervalo, un círculo cuyo relleno es una fórmula de la proporción:
rojo, ámbar, verde). Los maestros DVCALL de Microsoft no se copian. El maestro oculto del gráfico de datos
lleva los elementos; el `visDGDisplayFormat` del propietario lo nombra por GUID. El propietario pasa a ser un grupo,
las llamadas son hijas cuyas celdas de valor son fórmulas sobre la fila del propietario, y cada una almacena en caché
lo que Visio calcularía. Las posiciones son las ocho de la galería Position, guardadas como puntos
`visDGDefaultPos` (`PNT(5,5)`: más allá del borde lejano en cada eje, `-1` más allá del borde
cercano, 2 centrado); los elementos en una misma posición se apilan según `visDGStackHeight`. La lectura, Position,
Auto Space, Configure y la lista Advanced Data Graphics funcionan a partir de esas celdas
(`ui/data-graphic-native.ts`); una forma que es local, con geometría y sin partes marcadas,
toma el gráfico nativo, y cualquier otra conserva las formas marcadas.

**Qué lo mantiene correcto.** Las celdas de valor de las llamadas son fórmulas, pero el archivo también las almacena en caché
y el visor dibuja la caché. Tras las ediciones de Shape Data, actualización de datos, vínculo, desvínculo o cambio de tamaño, cada
gráfico nativo de las páginas afectadas se vuelve a escribir desde sus propias celdas con los mismos ID de forma
(`edit-data-graphic-refresh.ts`). Cambiar el tamaño, eliminar y duplicar el propietario se ejecutan con el
gráfico retirado y escrito de nuevo después (las ediciones de grupo rechazan los miembros de plantilla que
llevan sus propias fórmulas de pose): un cambio de tamaño dispone las llamadas para el nuevo tamaño, y una copia tiene su
propio gráfico. Dar formato a un propietario da formato a las celdas de la propia forma y no a las llamadas. Hicieron falta tres pequeños
cambios en el código compartido: el analizador de fórmulas lee un GUID entre llaves como texto, `USE` es una
función que no lee ninguna celda, y una edición de Shape Data no se rechaza porque una llamada lea la
fila.

**Revisado en Visio 16 mediante COM (`Visio.InvisibleApp`, un archivo de `set-data-graphic`).** El
`DataGraphic` de la forma lee `Data Graphic`; las tres llamadas informan `IsDataGraphicCallout`
True y nombran sus maestros; sus pines están debajo, debajo y arriba a la derecha de la forma, como
se escribió. Fijar `Prop.Sales` en 10 y `Prop.Region` en `South` mediante COM cambia el campo de la
llamada de texto a `South`, el `Prop.msvCalloutField` de la barra y del icono a 10, su
`PercentFilled` a 0.2 y el relleno del icono a rojo, y la página exportada dice `Region: South`.
Es decir, las llamadas siguen a los datos en el propio Visio, no solo en nuestro visor.

**Pendiente.** Una instancia de un maestro de plantilla (cada forma de Data Visualizer) y un grupo
ordinario siguen recibiendo las formas marcadas: Visio crea ahí un grupo con una copia heredera, y las reglas de
miembros y de fórmulas de pose de las ediciones de grupo la rechazan. Los maestros de llamada son nuestros: la
galería de estilos de barras de datos, conjuntos de iconos y formas de llamada de Visio (DVCALL) no se ofrece, y un
gráfico que Visio construyó con ellos se lee de vuelta pero se edita con los mismos tres tipos. El
control `msvDGPosition`, la capa `Data Graphic`, `msvDGCalloutGap` en la página y
`msvLastAppliedDataGraphic` no se escriben (el espacio es un 0.05 in literal en las fórmulas). El cuadro de diálogo
Edit Data Graphic de Visio no se abrió con nuestro archivo (COM no puede manejar un diálogo); aquí se dibujan una barra y una
llamada de icono, pero su aspecto se revisó en el visor, no se comparó píxel a píxel
con el de Visio. Agrupar un propietario, desagruparlo y cambiar su forma no son compatibles.

## Celdas de tabulación, revisadas frente a Visio 16, 2026-10-31 {#tab-stop-cells-checked-against-visio-16-2026-10-31}

Visio 16 guarda las tabulaciones de un párrafo en una sola fila Tabs (la que selecciona un marcador `tp`, la fila 0 por
defecto) como pares de celdas numerados contando desde 0: `Position0` en pulgadas con `Alignment0`, luego
`Position1` y `Alignment1`. Los maestros de plantilla que distribuye Microsoft lo muestran (Entity en
ENTITY_M.VSSX: 0.25 y 0.75 in, izquierda; Pivot Node en DRILLD_M.VSSX: 1 in, alineación 2), y una forma
de página que Visio 16 volvió a guardar tras inyectar una tabulación conserva los mismos nombres con `U="IN"`. Nuestro
lector ya leía esos nombres, así que no cambió ningún código; las pruebas ahora usan el XML guardado por Visio
(`tab-stops.test.ts`). La muestra guardada por Visio la registra `scripts/office/visio/record-visio-tab-stops.ps1`.

Sin cerrar: COM no puede añadir tabulaciones. La sección Tabs rechaza `AddRow` ("Operation not allowed
for this row type") y las escrituras de celdas en una forma de texto no se conservan al guardar ni al reabrir, así que
Visio mismo no escribió ninguna tabulación. Los códigos de alineación 1 a 3 (centro, derecha, decimal) siguen el
orden documentado y no se compararon con la composición de texto de Visio, que COM no expone.
Las tabulaciones de una fila superior a 0 no se ven en ninguna plantilla ni archivo guardado.

## Pasada de terminología de configuración regional, 2026-10-31 {#locale-terminology-pass-2026-10-31}

Las cadenas de de, es, fr y zh-CN añadidas para las pestañas Picture Format, Container Format, Org Chart,
Data Visualizer, Data Graphic Fields, Bevel y 3-D Rotation, Cross-Functional Flowchart y
la vista Backstage de Archivo se revisaron en cuanto a coherencia terminológica, no por un hablante nativo. Cambios:
de Bevel `Abschrägung` (a juego con "No Bevel"), `Container-Format` y `Container-Formatvorlagen`,
Backstage "Swimlanes" y "Verbindungslinien", y `.vsdx-Datei` en las cadenas de texto; es: redacción del mensaje
de cambio de tamaño del contenedor; fr Crop `Recadrer` (a juego con Crop to Square y Reset Crop); zh-CN
Add Comment `添加批注` (a juego con Comments). Los nombres de Picture Format (de, es, fr, zh-CN) ya
coincidían con los términos esperados. Las cadenas aún necesitan una revisión por un hablante nativo.

## Actualización de Data Visualizer y etiquetas de conectores, 2026-10-31 {#data-visualizer-refresh-and-connector-labels-2026-10-31}

- **Las etiquetas de los conectores son el texto propio del conector.** `create-line` acepta un `text` opcional; la línea
  obtiene un bloque de texto (`TxtPinX` en `Width*0.5`, `TxtAngle` de `-Angle` para que la etiqueta se mantenga horizontal)
  y un elemento `Text`, de modo que una etiqueta se mueve, se redirige y se elimina con su conector. Visio 16 abrió
  un archivo de Data Visualizer mediante COM y leyó `Yes` y `No` como el `Text` de los conectores. Los archivos dibujados por
  la versión anterior conservan sus cuadros de texto de etiqueta separados hasta la siguiente actualización, que los
  quita.
- **Una actualización conserva las formas cuya clave de fila coincide.** Un paso cuyo Process Step ID y Shape Type
  no han cambiado conserva su ID de forma, formato y conectores pegados: solo se actualizan su texto, Shape Data y
  (en un organigrama multifuncional, cuando cambió su Function) su calle. Un conector cuya clave
  `from>to` permanece y cuyos extremos se conservaron mantiene su ID y solo se actualiza el texto de su etiqueta.
  Los pasos cuyo Shape Type cambió, las filas nuevas y los vínculos nuevos se dibujan; las filas y vínculos que ya no
  están en la tabla se eliminan. Las formas que añadió el usuario no se tocan.
- **Un solo paso de deshacer.** Dibujar o actualizar es una sola llamada a `applyEdits`. Una instancia de plantilla solo puede
  eliminarse en una transacción formada únicamente por eliminaciones, así que `delete-shape` acepta `deferred: true`: el editor
  ejecuta esas eliminaciones después del resto del lote en una transacción propia, siendo aún una sola llamada para
  quien llama. (Actualización 2026-12-29: los demás lotes que eliminan un grupo o una forma de plantilla entre otras
  ediciones se ejecutan en el orden indicado, `edit-delete-runs.ts`.)
- **Sigue abierto: maestros de gráficos de datos.** Los gráficos de datos siguen siendo formas marcadas separadas. Hallazgos para
  quien continúe: `Shape.DataGraphic = master` mediante `InvisibleApp` de Visio 16 importa los
  maestros del gráfico al documento pero no lo enlaza a la forma (al leer `DataGraphic` de vuelta
  está vacío y la página no recibe llamadas), de modo que aplicar uno no se pudo capturar aquí mediante COM.
  Lo que escribe el propio Visio se leyó en sus plantillas PivotDiagram distribuidas: el propietario pasa a ser un
  `Group` cuyos hijos incluyen una copia heredera de la forma original (`MasterShape`) y una
  instancia por cada elemento de llamada (`Border rectangle`, `Text callout`, ...), cada una una instancia de maestro
  de plantilla cuyas celdas son fórmulas sobre las filas `Prop` del propietario (`visDGCalloutItem`,
  `visDGDefaultPos`, `visDGMinBorderSize`, filas User `visDGCBVFill`), además de un control `msvDGPosition`
  en el propietario, una capa `Data Graphic` y el gráfico mismo como maestro oculto del tipo gráfico de
  datos que lleva `visDGNextItemID` y `msvDGCalloutGap`. Escribir eso requiere los maestros de elementos de llamada
  (los de Microsoft, de la plantilla `DVCALL`) y una conversión de propietario a grupo, que
  no se intentó. Data Visualizer sigue sin usar el servicio de plantillas en línea de Visio.

## Controladores de control, acciones de forma, celdas User y Scratch y tabulaciones, 2026-10-30 {#control-handles-shape-actions-user-and-scratch-cells-and-tab-stops-2026-10-30}

El modelo ahora lleva las filas Controls de cada forma (`controls`: posición local, indicador, qué ejes puede
cambiar un arrastre y por qué no), las filas Actions (`actions`: texto de menú, marcada, deshabilitada, invisible,
clave de orden y si el editor la ejecuta), las celdas User (`userCells`), las filas Scratch (`scratch`) y
las tabulaciones de cada párrafo (`tabs`), todo combinado con las filas del maestro. Una forma seleccionada
dibuja un cuadrado amarillo por control (gris cuando no puede moverse). Arrastrar uno por un eje libre (XCon o
YCon de 0 y una fórmula X o Y que sea una proporción del tamaño, opcionalmente dentro de `BOUND(...)`)
confirma una edición `set-control`: la celda pasa a ser `Width*r` o `Height*r` dentro de sus propios límites BOUND,
como la escribe Visio, el valor se limita a esos límites, y cada caché de geometría, punto de conexión y
bloque de texto que se deriva se recalcula con el evaluador de instancias (las instancias de plantilla
escriben cachés `F="Inh"`, las formas locales actualizan sus valores en caché). Una fórmula que el evaluador no puede
recalcular, un eje bloqueado o una fórmula que no es una proporción rechazan el arrastre con el motivo y
no escriben nada. Revisado frente a Visio 16 mediante COM (`scripts/office/visio/record-visio-controls.ps1`, prueba
opcional `edit-control-native.test.ts`): arrastrar el eje libre de Can, Parallelogram, Trapezoid, Chevron, Cube y Cone
de Basic Shapes al 30% guarda las mismas celdas, unidades y fórmulas
y la misma geometría analizada (el límite del Cone es otra celda de geometría). Cross y Drop
se soltaron sin un primer controlador libre en esa ejecución y no se compararon. La geometría se actualiza
al soltar; nada se recalcula en vivo durante el arrastre.

El menú contextual de la forma lista las filas Actions (marcadas y deshabilitadas conservadas, orden SortKey, el
motivo como sugerencia de una entrada deshabilitada). Una acción se ejecuta cuando su fórmula es
`SETF(GetRef(cell), value)`, sola o sumada, sobre una celda de la propia forma; el valor se
evalúa, se escribe como valor simple, se recalculan las dependientes y los textos de Menu que son
`IF(..., "a", "b")` se actualizan. Revisado frente a Visio 16 (`scripts/office/visio/record-visio-actions.ps1`,
`edit-action-native.test.ts`) para la acción `Show Box` de Annotations Callout: la página guardada coincide
celda por celda (salvo el orden de las secciones). Las demás funciones se deshabilitan con su nombre.

Las tabulaciones se componen para texto alineado a la izquierda desde el margen izquierdo del bloque de texto: tabulaciones izquierda, centro,
derecha y decimal, y luego pasos de 0.5 in. No se pudo producir ningún archivo creado por Visio con tabulaciones explícitas
(la automatización de Visio no añade tabulaciones), de modo que los nombres de celda Tabs (`Position<n>`,
`Alignment<n>`) siguen la documentación, se supone el valor por defecto de 0.5 in, y las líneas centradas,
alineadas a la derecha y justificadas conservan la antigua composición de una sola serie. Las celdas User y Scratch aún no tienen
editor.

## Sugerencias de cambio de tamaño y adorno de tema, 2026-10-30 {#resize-hints-and-theme-embellishment-2026-10-30}

El cambio de tamaño ahora ajusta el punto del controlador en movimiento a los bordes y centros de otras formas
visibles (Dynamic Grid) y a las guías mostradas, usando el umbral del movimiento; el arrastre ajustado se resuelve de nuevo
desde el puntero, y Alt deja fuera el ajuste durante el arrastre. Cada eje ajustado se dibuja como una
línea de alineación, y se perfila una forma cercana cuyo ancho o alto sea igual al del resultado
(`src/core/visio/ui/resize-snap.ts`). Ctrl cambia el tamaño respecto al centro, tanto para una forma como para
una selección; Mayús conserva las proporciones. Los detalles del gesto no están verificados frente a Visio:
COM no puede manejar el puntero, así que Ctrl y Alt siguen el comportamiento de teclado que entendemos, y el
estilo del contorno es nuestro.

Design > Variants > More > Embellishment ofrece Low, Medium y High. Cada uno escribe la celda
`EmbellishmentIndex` de la página (Low 1, Medium 2, High 3, los valores en
`VISIO_EMBELLISHMENT_INDEX`), solo en su propia edición. Visio 16 acepta la celda y la conserva
al guardar. La correspondencia entre nivel e índice no se ha comparado con la galería de Visio, y la
geometría del adorno no se dibuja.

## Ajuste de imagen, recorte y opciones de contenedor, 2026-10-30 {#picture-adjust-crop-and-container-options-2026-10-30}

Picture Format > Adjust ahora fija Brightness y Contrast a partir de los valores predefinidos de Visio, de -40% a +40%.
Visio 16 guarda ambos como celdas de forma simples (`Brightness`, `Contrast`, de 0 a 1, 0.5 neutro), no
en una sección Image; el visor los dibuja con una transferencia de color SVG. Desde 2026-12-27 esa transferencia
es la que usa Visio 16 y también se dibuja Gamma, y Blur, Sharpen y Denoise cambian los píxeles como
en Visio (`src/core/visio/__fixtures__/picture-adjust-native.md`). Lo hace un worker cuando se
pinta la página, para hasta 40 millones de píxeles por página; la imagen sin ajustar se muestra hasta que está lista, y un aviso
indica dónde se queda así. Denoise deja tal como está un PNG o GIF opaco con paleta,
que Visio cambia un poco. Crop to Square y Reset
Crop escriben `Width`, `Height`, `PinX/Y`, `ImgOffsetX/Y` e `ImgWidth/Height` y mantienen la
escala de la imagen, también en los metarchivos. Desde 2026-12-28 las cuatro últimas son proporciones del marco, como las escribe
Visio para una imagen importada, de modo que una imagen recortada crece con su marco. El recorte por arrastre libre no se ofrece.
Format Picture fija los siete ajustes en un solo cuadro de diálogo.

En un PNG, JPEG, GIF o TIFF incrustado, **Auto Balance** mide la luminancia del recorte visible, ponderando los
píxeles por su opacidad. Ajusta el intervalo del percentil 1 al 99 a los controles de brillo y contraste
del visor y escribe ambas celdas. La imagen original sigue disponible para ajustes manuales.
Esta aproximación no tiene una medición independiente frente a Auto Balance de Visio.

**Compression** ofrece 330, 220, 150 y 96 ppp al tamaño mostrado completo de la imagen, teniendo en cuenta
la escala del dibujo. Conserva el formato original, la transparencia PNG y las áreas recortadas.
Rechaza las partes de medios compartidas y las sustituciones que no reducirían el tamaño de la imagen. Otros formatos
de imagen quedan fuera de estos dos comandos. `edit-picture-raster.test.ts` comprueba los cambios del paquete y
`e2e/visio/picture-adjustments.spec.ts` comprueba ambos comandos con deshacer, rehacer y reapertura en
las seis demos.

Container Format: Margins escribe `User.msvSDContainerMargin` (pulgadas), Automatic Resize escribe
`User.msvSDContainerResize` (0 sin cambio de tamaño automático, 1 expandir según sea necesario, 2 ajustar siempre al contenido)
y Lock Container escribe `User.msvSDContainerLocked` (BOOL). Visio 16 informa de las mismas celdas
mediante `ContainerProperties` (`ResizeAsNeeded`, `LockMembership`, `FitToContents`). Un contenedor
bloqueado rechaza los cambios de pertenencia, y las formas que se mueven hacia dentro o fuera de él lo dejan intacto.
Fit to Contents ahora toma el cuadro de los miembros sea cual sea el modo de cambio de tamaño, de modo que reduce un contenedor
que se expande según sea necesario; el margen y la holgura del encabezado coinciden con el ajuste expandido.

Los cuadros Width y Height del grupo Size (Shape, Picture y Container Format) confirman mediante
el mismo cambio de tamaño del núcleo que Size & Position.

Sin verificar frente a la galería de Visio: los porcentajes predefinidos y las etiquetas de Margins (None,
Narrow, Normal, Wide) son una elección del editor, y el recorte de imagen se revisó solo mediante ida y vuelta de celdas,
no mediante renderizado. Las cadenas de de/es/fr/zh-CN no están revisadas.

## Cambio de tamaño de grupos y selecciones, 2026-10-30 {#group-and-selection-resize-2026-10-30}

- **El cambio de tamaño de grupo** escala los grupos anidados (de forma recursiva, cada grupo respecto a su propio nuevo tamaño) y
  los miembros girados o volteados. Visio 16, manejado mediante COM sobre un grupo de un rectángulo simple, uno de 30 grados, uno de 90
  grados y uno con FlipY (un par en un grupo anidado), calcula el tamaño local de un miembro como
  `W' = W(cos^2 sx + sin^2 sy)` y `H' = H(sin^2 sx + cos^2 sy)` con los pines escalados por `sx` y `sy`;
  los guarda como fórmulas `Sheet.N!Width*a+Sheet.N!Height*b`. El núcleo escribe las mismas fórmulas
  y conserva las creadas manualmente que ya siguen la pose. `edit-group-resize-native.test.ts` comprueba
  cada celda de miembro que Visio leyó de vuelta (`__fixtures__/group-nested-rotated.*`).
- **El cambio de tamaño de selección** admite grupos, formas giradas y volteadas (la misma regla del coseno al cuadrado en
  los ejes de la página, a partir de la transformación guardada; ángulos sin cambios), formas con conectores pegados (el núcleo
  los redirige por comando) y formas en capas desbloqueadas (`edit.ts` rechaza una capa bloqueada
  para cualquier llamador). Esa regla para una multiselección libre es la regla de grupo de Visio aplicada por analogía; no
  se midió por separado.
- **Sigue rechazado:** véase "Glue through groups and stencil members, 2026-10-31" más abajo.

## Separación de conectores paralelos {#parallel-connector-spacing}

Configurar página > Layout and Routing guarda Separate (LineAdjustFrom) y las separaciones de línea horizontal y
vertical (LineToLineX y LineToLineY, en pulgadas del dibujo). El siguiente dibujo o
reenrutado las usa. Seleccione **All lines** para separar los conectores que comparten la misma forma.
El valor predeterminado en ángulo recto separa las líneas no relacionadas.

El pegado a una forma completa puede deslizarse por un lado alineado con la página sin cruzar una esquina ni
un obstáculo. Un tramo único necesita espacio en ambos extremos. Cada tramo de un codo puede moverse de forma
independiente. Los extremos libres, el pegado fijo, las formas giradas y los destinos con puntos de conexión explícitos se quedan donde están.
El enrutador prueba hasta seis separaciones en cualquier dirección y deja un tramo en su sitio si
no hay espacio. No redistribuye las líneas existentes al insertar. Esto aproxima la colocación de
Visio. Otros valores predeterminados de enrutado y LineAdjustTo siguen abiertos.

`edit-connector-spacing.test.ts` comprueba las rutas guardadas y el pegado tras dibujar tres líneas
paralelas, compara las vistas previas de arrastre con los resultados del movimiento y cubre codos, líneas verticales y las cuatro
políticas. `viewer-page-setup.test.ts` comprueba deshacer y rehacer. La prueba de navegador de Layout and Routing
guarda y vuelve a abrir los ajustes.

## Pegado a través de grupos y miembros de plantilla, 2026-10-31 {#glue-through-groups-and-stencil-members-2026-10-31}

- **Pegado anidado.** Visio 16 (COM) sobre un grupo de dos rectángulos con un conector Dynamic pegado a
  uno de los miembros: PinX del grupo +3 sitúa el inicio del conector en (5.5, 4); Width x1.5 y Height x2 respecto al
  pin central en (5.0, 4.5); Angle 0.5 rad en (5.1836, 3.9204); el extremo libre queda en (8, 6.5). El
  núcleo ahora compone la transformación de la cadena de grupos para un destino de pegado a cualquier profundidad, redirige con el
  enrutador existente y da los mismos números (`edit-group-glue-native.test.ts`,
  `__fixtures__/group-glued-connector.vsdx`).
- **Pegado a grupo completo.** Connector y AutoConnect pueden apuntar al cuadro de alineación de un grupo local.
  Un conector pegado a PinX o PinY sigue al grupo en un movimiento, un cambio de tamaño anclado y un
  giro. `edit-group-glue-native.test.ts` redirige el conector del fixture al grupo
  y comprueba la vista previa, los extremos guardados y las filas Connect reabiertas frente a la geometría del cuadro.
  Estos casos de pegado directo no tienen una medición independiente de Visio. `ui/auto-connect.test.ts`
  cubre la creación de una nueva línea hacia un grupo local y el movimiento de ese grupo.
- **Puntos fijos en grupos locales.** Al hacer clic en un miembro con la herramienta Connection Point se añade un
  punto al grupo de nivel superior. El punto conserva su fracción del ancho y el alto del grupo.
  La prueba de navegador de `e2e/visio/connectors.spec.ts` dibuja hasta ese punto y comprueba deshacer y
  rehacer. `edit-group-glue-native.test.ts` redirige el fixture a un punto nuevo y comprueba los
  extremos guardados tras un movimiento, un cambio de tamaño, un giro de un cuarto, una renumeración y una eliminación. Una fórmula
  aparte que lea el mismo punto sigue bloqueando el cambio de tamaño. Estos casos usan expectativas calculadas.
- **Destinos de pegado girados.** COM a 0.5 rad sobre una caja de 1.5 x 2 y sobre una caja de 2 x 0.75 a 30 grados
  (el caso registrado anteriormente) muestra el extremo pegado donde la línea horizontal o vertical que pasa por el
  centro cruza el lado opuesto, o en el punto medio del lado cuando esa línea sale por el
  lado vecino. El núcleo usa esa regla para cualquier forma que no esté en los ejes de la página (antes usaba el
  punto medio del lado girado, que solo coincidía con el caso de 30 grados). No se modela: a 1.2 rad Visio además
  deslizó el extremo a lo largo del lado hasta la coordenada del otro extremo.
- **Miembros de plantilla y de grupos en capas.** Visio 16: un grupo formado por una instancia de Rectangle de plantilla y un
  rectángulo en la capa L1, con cambio de tamaño x1.5 por x2, da los pines de los miembros, los tamaños y el extremo del conector pegado
  en `edit-group-stencil-resize-native.test.ts`. El núcleo escribe PinX, PinY,
  Width y Height del miembro de plantilla como fórmulas `Sheet.N!Width*k`, actualiza las cachés de geometría heredada
  y de conexión mediante el escritor de instancias, y rechaza una capa bloqueada en cualquier miembro.
- **Selecciones.** Una multiselección puede contener instancias de plantilla (cada una se redimensiona y mueve por la
  vía de instancia única; la pose resultante se demuestra después, no se midió frente a Visio) y
  conectores cuyos dos extremos están pegados dentro de la selección (se redirigen con las formas; no
  se trasladan).
- **Conectores dentro de grupos.** Un conector Dynamic pegado a dos hermanos permanece en el
  grupo. Mover el grupo conserva la ruta local. Al girar y cambiar el tamaño, el editor enruta
  entre los miembros transformados en la página y luego convierte todos los vértices al marco del grupo.
  Un extremo flotante en un rectángulo girado puede encontrar el borde adyacente en el rayo que pasa por su centro.
  `scripts/office/visio/record-visio-group-connector.ps1` registra un dibujo hecho con AutoConnect.
  Visio 16 reabrió los archivos editados tras una traslación, un giro de 0.5 radianes y un cambio de tamaño centrado
  a 7 por 4 pulgadas. Los tres conservaron ambas conexiones. Los extremos, el codo y el pin del texto coincidieron con los resultados
  nativos con una diferencia de 0.000001 pulgadas. `edit-group-connector.test.ts` usa las lecturas de página y celdas capturadas.
  Otros ángulos, disposiciones de obstáculos y estilos de conector no tienen tal medición.
- **Límites restantes.** Group y Ungroup no pueden reasignar conectores a otro padre. Los grupos que contienen otras
  líneas, extremos libres, orígenes de pegado externos o instancias de maestros de grupo pueden seguir bloqueando las ediciones,
  igual que los miembros de plantilla con fórmulas de pose distintas del tamaño del grupo. Un conector en una
  selección sigue necesitando ambos extremos pegados dentro de la selección.

## Conexiones de datos, claves y colocación de gráficos, 2026-10-30 {#data-connections-keys-and-graphic-placement-2026-10-30}

- **Conexión de datos.** Visio 16 (COM de solo lectura, `DataRecordsets.Add` sobre un CSV) escribe
  `visio/data/connections.xml` (`DataConnections`, `DataConnection ID ConnectionString Timeout`),
  relacionado desde el documento como `.../relationships/connections` con tipo de contenido
  `application/vnd.ms-visio.connections+xml`, y un `DataRecordSet` lleva `ConnectionID`,
  `Command` y `RowOrder`. La importación ahora escribe las mismas partes (`data-connections.ts`), compartiendo una sola
  conexión entre conjuntos de registros con una cadena igual y descartándola con el último conjunto de registros. Un
  navegador solo conoce el nombre del archivo, así que `Data Source` es ese nombre (o `.` para una carpeta de CSV), no una
  ruta; habría que indicarle a Visio dónde está el archivo. No se ha verificado que Visio acepte nuestra conexión.
- **Clave primaria.** `SetPrimaryKey(2, ["ID"])` en Visio 16 escribe `<PrimaryKey ColumnNameID="ID"/>`
  después de `DataColumns` y descarta `RowOrder`. Custom Import toma una columna de identificador único y
  escribe lo mismo; el analizador lo lee.
- **Actualizar por clave.** `matchRefreshedRows` asigna cada fila antigua a una fila actualizada por el texto de la clave (o
  por posición cuando no hay clave); las formas vinculadas siguen a su fila, actualizan sus valores, y una
  forma cuya fila desaparece conserva sus valores y se desvincula. `visioRefreshReport` indica al usuario
  cuántas coincidieron, qué formas perdieron su fila y cuántas filas son nuevas. Se rechaza una tabla actualizada sin
  la columna clave.
- **Link Data.** El comando de la pestaña Data abre la ventana External Data (el vínculo por arrastre, por fila seleccionada
  y por una columna clave ya existía), importando primero cuando no hay conjunto de registros.
- **Position, Configure, Auto Space.** Los gráficos generados recuerdan su campo, posición e intervalo
  resuelto en su fila de marcador (indicador y formato). Position vuelve a dibujar los gráficos de un propietario en
  uno de ocho lugares a su alrededor, Configure reabre el cuadro de diálogo Data Graphics con esos valores, y
  Auto Space apila los gráficos que comparten lugar. Los gráficos siguen siendo formas marcadas separadas, no
  maestros de gráficos de datos de Visio, de modo que su colocación es propia de este visor.
- **Sigue abierto.** Los maestros de gráficos de datos de Visio (véase la entrada de Data Visualizer más abajo).

## Data Visualizer, Data Graphic Fields y Advanced Data Graphics, 2026-10-30 {#data-visualizer-data-graphic-fields-and-advanced-data-graphics-2026-10-30}

- **Data Visualizer.** Data > Data Visualizer > Basic Flowchart o Cross-Functional Flowchart lee
  un CSV o libro local (primera hoja, fila de encabezado) con las columnas Process Step ID, Description,
  Next Step ID, Connector Label, Shape Type y Function (se puede descargar un CSV de plantilla).
  Next Step ID y Connector Label aceptan listas separadas por comas emparejadas por posición. Shape Type se asigna
  a maestros de Basic Flowchart (Process, Start, End, Decision, Subprocess, Data, Document, ...);
  los tipos desconocidos se dibujan como Process y se informa de ello. Los pasos son instancias de plantilla con conectores
  pegados y cada columna como Shape Data; la variante multifuncional construye calles a partir de
  Function. Refresh Diagram vuelve a dibujar las formas generadas a partir de la tabla editada (los pasos que permanecen
  conservan su posición; los nuevos pasos van bajo su predecesor); las formas que añadió el usuario se conservan.
  Sin verificar frente a la salida del propio Data Visualizer de Visio, que es un servicio en línea. Las etiquetas
  de conectores son cuadros de texto (aquí un conector no tiene bloque de texto) y no siguen al conector.
  Las formas generadas se marcan con una fila oculta `_ooxmlVisualizer`. Una página sin tamaño
  explícito no se agranda para un diagrama ancho.
- **Data Graphic Fields.** Un panel lista los campos Shape Data visibles de la forma seleccionada; una
  casilla marcada muestra el campo como una llamada de texto, y desmarcarla quita esa llamada.
- **Advanced Data Graphics.** Edit Data Graphic lista los elementos de una forma (llamada de texto, barra de datos,
  conjunto de iconos, Color by Value, cada uno con su campo y posición) y los añade, edita o elimina. Una
  forma ahora puede contener varios elementos de un mismo tipo para distintos campos; los elementos que comparten lugar se apilan.
- **Sin hacer.** Escribir maestros de gráficos de datos reales de Visio: no se intentó (no se ejecutó Visio para
  capturar su salida), así que los gráficos siguen siendo formas marcadas separadas.

## Opciones de exportación a PDF y fuentes incrustadas, 2026-10-30 {#pdf-export-options-and-embedded-fonts-2026-10-30}

- **Opciones de publicación.** File > Export > PDF tiene Pages (todas, página actual, intervalo de páginas sobre las
  páginas en primer plano) y mantiene abierta la página Export después, con el informe por página: vectorial o
  imagen (y por qué), qué perdió cada página, fuentes incrustadas y fuentes rechazadas.
- **Degradados, sombras, resplandor.** Los degradados lineales y radiales son sombreados axiales y radiales de PDF
  (funciones exponenciales encadenadas, unidades del cuadro delimitador y `gradientTransform` respetados, pintados
  con `sh` dentro del recorte del relleno). Un sombreado en escala de grises equivalente en una máscara de luminosidad
  conserva la transparencia por parada, incluida la transformación del degradado (`viewer-pdf.test.ts`).
  Una sombra desenfocada admitida es una imagen con máscara suave. Desde 2026-12-22 (`pdf-svg-effects.test.ts`) un
  contorno con degradado es un patrón de sombreado a lo largo del trazo, visto a través de una máscara cuando sus paradas difieren en opacidad, un resplandor es una
  imagen difuminada de la forma ensanchada, un reflejo se desvanece mediante una máscara de luminosidad (su desenfoque es
  una imagen) y los bordes suaves son una máscara difuminada sobre la forma vectorial. El resplandor de un grupo también es una
  imagen (`pdf-copies.ts`). Aquello de lo que el escritor no tiene contornos (un resplandor alrededor de una imagen o de texto en una
  fuente estándar, un reflejo difuminado de ellos y un patrón personalizado con bordes suaves) lo
  pinta el navegador en una imagen con el mismo detalle (200 píxeles por pulgada para el patrón), para hasta 200 efectos por página (`pdf-effect-pictures.ts`). Pasado ese límite, para una imagen junto a texto en
  una fuente suministrada y cuando el navegador no pinta nada, se simplifica y el informe lo indica.
- **Rellenos de trama.** El PDF repite la tesela PNG de 8 × 8 de Visio a seis puntos por repetición, incluida
  su transparencia y los ejes alineados con la página. Las rutas circundantes siguen siendo vectoriales y el texto sigue
  siendo seleccionable (`render-fill-pattern.test.ts`). Los degradados de región formados por varios triángulos
  y las tramas que el exportador no puede decodificar siguen requiriendo una página de imagen.
- **Fuentes incrustadas.** La opción `fonts` (todos los bindings, y `visio-viewer.fonts`) acepta archivos de
  fuentes del anfitrión; las entradas de bytes (y las entradas de URL `data:`/`blob:`) se incrustan aquí, y
  las mismas tipografías se registran para mostrarse antes de que el texto de un dibujo cargado se componga por primera vez y
  en el marco de File > Print, de modo que la pantalla, la impresión y el PDF usan una misma tipografía. La opción más antigua
  `visio-viewer.pdfFonts` (obsoleta, solo PDF) sigue añadiendo archivos TrueType a continuación. El texto en una
  familia coincidente (y cualquier texto fuera de WinAnsi que cubra una fuente suministrada) se escribe como una
  fuente Type0/CIDFontType2 en subconjunto con CID secuenciales, anchos `/W` de la fuente y un
  CMap ToUnicode, de modo que sigue siendo seleccionable. El generador de subconjuntos (`core/text/truetype`) renumera los glifos, reescribe
  los componentes compuestos y descarta el hinting; las fuentes TrueType con licencias `fsType` restringidas o
  sin subconjuntos se rechazan y se informa de ello. Una fuente OpenType con contornos CFF se incrusta
  entera; una direccionada por CID (como muchas de Asia oriental), solo con los glifos usados. Revisado con extracción de texto de `pypdf` y un
  renderizado de `pymupdf` de un subconjunto de Arial (latín, signo menos, griego, cirílico). No se incluye nada.
  Sigue abierto: XPS, desenfoque del resplandor, bordes suaves y reflejos.
- **Flujos comprimidos, 2026-10-30.** Cada flujo que crea el escritor es Flate (`/FlateDecode`):
  el archivo de fuente (`/Length1` sigue siendo el tamaño sin comprimir), ToUnicode, el contenido de página y las imágenes
  sin procesar. Las imágenes que ya llevan un filtro (Flate o JPEG) se escriben tal cual. La compresión
  deflate es `zlibCompress` en `ooxml-core/opc` (el `fflate` que el núcleo ya distribuye).
- **El backstage de Archivo habla el idioma de la interfaz, 2026-10-30.** Las páginas, mosaicos, el panel de opciones
  de PDF, el informe de exportación y los mensajes de estado del backstage pasan por los mismos diccionarios que
  la cinta (`locales/*-backstage.ts`). Sigue en inglés: los elementos Lit con shadow DOM de la navegación
  (Account, presencia, controles de vista previa de impresión) y las notas de degradación por página que escribe el núcleo.

## Ediciones de calles en organigramas multifuncionales creados por Visio, 2026-10-30 {#lane-edits-on-visio-built-charts-2026-10-30}

- **Los organigramas creados por Visio admiten ediciones de calles.** El marco, Swimlane List, Phase List, las calles y los
  separadores se reconocen por sus maestros (CFF Container, Swimlane List, Phase List, Swimlane,
  Separator). Insert Swimlane copia la calle vecina (nuevos ID y GUID, mismo maestro), Delete
  Swimlane la quita junto con sus conexiones, Resize vuelve a apilar. `cff-recalc.ts` recalcula los valores
  en caché de las instancias de maestro a partir de las fórmulas del maestro con el intérprete del editor; en el
  archivo de prueba nativo reproduce cada caché que escribió Visio (cero diferencias), y conserva la caché
  de cualquier celda que no pueda evaluar (tema, colores, medidas de texto). Se conserva el área de título que el marco de Visio
  mantiene sobre las calles. Visio 16 abrió el archivo editado e informó del contenedor,
  ambas listas y la nueva calle en el orden de Swimlane List.
- **Iniciador vertical.** File > New ofrece Cross-Functional Flowchart (Vertical).
- **Carga.** Las formas cuyo centro está en una calle se unen a los miembros de esa calle en el modelo; el orden de la lista
  no se toca. Las partes guardadas no cambian.
- **Sigue abierto.** Los organigramas que crea el editor no son instancias de los maestros ocultos de Visio; las fases,
  las opciones y la Direction de un organigrama creado por Visio se rechazan; los arcos de encabezado del maestro
  (`_ELLIPSE_*`) y las fórmulas `DEPENDSON` a nivel de página no se evalúan, así que sus cachés permanecen.
  Fijar la altura de una calle mediante COM en el archivo de prueba cuelga el complemento CFF de Visio, así que no se usó
  ningún oráculo de recálculo en vivo más allá de las cachés guardadas.

## Organigramas multifuncionales nativos, 2026-10-30 {#native-cross-functional-flowcharts-2026-10-30}

- **Estructura de Visio.** `create-swimlanes` ahora escribe lo que Visio 16 construye con su propia
  plantilla Cross-Functional (leída mediante COM): un marco CFF Container que contiene una Phase List y
  una Swimlane List (`msvStructureType` List, `msvSDListDirection`, categorías), las calles como miembros de lista
  y los separadores como miembros de Phase List, todo vinculado mediante fórmulas `Relationships`.
  `ContainerProperties` y `GetListMembers` de Visio informan del contenedor, ambas listas, el orden de
  calles y los separadores de nuestros archivos. Las listas, calles y el marco son formas simples con las
  filas como celdas directas: los maestros CFF ocultos de Visio (y por tanto su complemento, que inserta calles y
  gestiona las soltadas) no se escriben, y las calles de grupo de maestro de un organigrama creado por Visio se leen
  y se planifican, pero las ediciones de calles las rechazan.
- **Números de relación corregidos.** El tipo contenedor a miembros es 1 y miembro a contenedor
  es 4 (miembros de lista 2 y 5, listas hermanas 11); el editor los tenía invertidos. Los archivos guardados antes
  se siguen leyendo.
- **Dirección, etiquetas de fase, crecimiento de página, un solo paso de deshacer.** Direction > Horizontal o Vertical
  gira un organigrama (las calles conservan su tamaño, las formas se llevan al lugar reflejado, las barras giran);
  los separadores llevan un nombre de fase y Phase List conserva su orden; la página crece (a la derecha y
  arriba) con el marco en el mismo lote; eliminar una calle con formas de plantilla es un solo lote.
  Los organigramas de contenedor simple se pasan a listas en su primera edición.
- **Observado.** Al cargar, Visio añade las formas bajo una lista a los miembros de esa lista; es inofensivo para el orden
  de la lista pero no es lo que guarda el propio Visio.

## Tipos de organigrama, pegado a puntos de conexión y cambio de tamaño de Belt, 2026-10-31 {#org-chart-types-connection-point-glue-and-belt-resize-2026-10-31}

- **Cambio de tipo.** Org Chart > Subordinate sobre un Position Belt sin subordinados ahora
  lo reemplaza por una instancia del maestro Manager Belt (`ui/org-chart-belt.ts`): la nueva
  instancia se suelta en el lugar de la antigua, toma su texto y las cinco filas Shape Data del organigrama,
  cada conector pegado a la forma antigua se pega a la nueva (conservando su punto de conexión),
  el árbol se dispone con el nuevo id y la forma antigua se elimina al final, todo en
  un solo paso de deshacer. El id de forma de la posición cambia. Un compañero es siempre un Position Belt (el
  compañero de un asistente es un Assistant Belt) y un asistente nunca asciende a su jefe.
- **No verificado.** Si Visio también convierte un Manager Belt de vuelta en Position Belt cuando se va su
  último subordinado: su complemento de organigramas (ORGCHART.DLL) no se ejecuta bajo COM, así que la
  regla no se puede observar con una revisión de archivo. Aquí no se revierte nada. Leído mediante COM en su lugar:
  un Executive Belt soltado desde ORGCH_M.VSTX y pegado a un Position Belt mediante
  `Shape.CellsSRC(7, row, 0)` conserva ambos nombres y registra el pegado como FromCell BeginX ToCell
  `Connections.Bottom.X` y FromCell EndX ToCell `Connections.Top.X` (ShapeRouteStyle 3).
- **Pegado.** Las líneas de dependencia ahora se pegan al Bottom (fila Connection 3) del jefe y al
  Top (fila 0) del subordinado, escritas como `PAR(PNT(Sheet.N!Connections.X4,...))` con
  ToCell `Connections.X4` / `Connections.X1`, donde Visio nombra las filas
  (`Connections.Bottom.X`). Los maestros Belt nombran sus filas Connection (Top, Left, Right,
  Bottom, Float) y no les dan IX; el motor ahora numera esas filas por posición
  (`edit-stencil-connector.ts`), que es lo que necesita el pegado a esas filas. Una posición movida conserva su
  línea en los mismos puntos (el seguimiento y redirección existentes, cubiertos por una prueba). La
  línea de un asistente sigue pegándose a toda la forma, ya que entra por el lado del asistente.
- **Cambio de tamaño.** Una instancia de maestro Belt puede redimensionarse. El recálculo de instancia conserva el
  valor guardado de una celda que mide el propio texto de la forma (`TEXTHEIGHT(TheText,TxtWidth)`) y
  la pasada de tamaño de texto que sigue a la edición la mide, como para otras formas dimensionadas por texto; una celda de datos
  calculada a partir de ese valor conserva su caché. Hicieron falta tres reglas de unidades: LineWeight y
  las celdas Img* son longitudes, y una celda User sin etiqueta cuya fórmula empieza con un literal
  de longitud (`5MM*DropOnPageScale`) es una longitud. Leído mediante COM: el Position Belt redimensionado
  (2 x 1.2 in) coincide con un Position Belt que Visio 16 redimensionó igual en 76 de 80 celdas (las
  otras tres son la posición y la altura del texto, que Visio midió para una forma
  vacía); la cuarta, el PinY del marco de la foto, difiere en 0.0035 in, porque el grosor de línea
  heredado del estilo se lee de la caché guardada. La fuente de una posición es la del tema, que el
  editor no mide, así que la altura del texto conserva su valor guardado (diagnóstico
  `edit-text-size-kept`).

## Maestros de organigrama, importación y texto de datos, 2026-10-30 {#org-chart-masters-import-and-data-text-2026-10-30}

- **Maestros.** Una posición es una instancia del maestro Executive Belt, Manager Belt, Position Belt o
  Assistant Belt de Visio, y una línea de dependencia es una instancia del conector Dynamic de la plantilla Organization Chart. Los cinco maestros (con sus estilos y el marcador de posición de foto) se copian
  de ORGCH_M.VSTX a `org-chart-stencil-data.ts` (`scripts/office/visio/gen-visio-org-stencil.mjs`) y se añaden a
  los maestros del dibujo en la primera suelta, conservando cada UniqueID y BaseID, de modo que la plantilla del documento
  los lista como lo hace Visio. Leído mediante COM: Visio 16 abrió la plantilla, un organigrama con un
  asistente y un subordinado añadidos, uno con una posición eliminada y una importación de doce personas, listó
  todos los maestros con los UniqueID de Visio, leyó Name, Title y ShapeType en cada posición (0, 1, 2, 5),
  el texto de cada una y ambos extremos de cada conector pegados (`Connects.Count` 2). Un maestro que
  contiene una imagen se copia con ella (un único `visio/media/image1.jpeg` compartido). El único cambio en los
  maestros: `DisplayMode` 2 en el grupo raíz, el valor que le da el estilo Normal de Visio, para que el texto
  de una posición se dibuje delante de su foto y cinta en un dibujo cuyo estilo Normal es el nuestro.
- **Asistentes.** Junto a la línea del jefe, en una banda propia entre la fila del jefe y la de
  sus subordinados (las filas inferiores dejan sitio); la línea baja desde el jefe y entra por el lado del
  asistente. El diseño ahora es un árbol ordenado (cada jefe sobre sus subordinados, una fila por
  nivel, los hermanos conservan su orden).
- **Importación.** Org Chart > Import Org Chart (también en la pestaña Data) lee un CSV o una hoja de Excel mediante el lector
  de la pestaña Data: columnas Name, Title y Reports To (el nombre del jefe, o el ID cuando hay
  una columna ID), y opcionalmente Department, Telephone, E-Mail y Type (Assistant). Los superiores son Executive
  Belts, las personas con subordinados Manager Belts, el resto Position Belts; el organigrama va a la
  derecha de lo que contiene la página, la página crece cuando no hay nada pegado en ella, un solo paso de deshacer.
- **Texto y datos.** El texto de una posición es su Name, y luego su Title; el cuadro de diálogo Define Shape Data
  lo reescribe cuando cambia cualquiera de las dos filas.
- **Eliminar.** La tecla Supr sobre una posición sola es Delete Position: un lote, un paso de deshacer
  (los conectores nuevos se sueltan y pegan primero, los antiguos y la posición se eliminan al final).
- **Cambios de motor que esto requirió.** Las instancias de grupo se registran como destinos de pegado; el conector
  de Org Chart (sin control TextPosition, estilo de ruta 3) es un conector Dynamic que el editor dispone,
  uniendo la parte inferior del jefe con la superior del subordinado; la foto de un maestro de grupo ya no
  impide mover el grupo; se importan los maestros con imágenes; las ediciones de página en un lote de suelta se ejecutan primero.
- **Sin hacer.** Cambiar el tamaño de una posición (la fórmula de altura de texto del maestro no se evalúa), el cambio
  de tipo cuando una posición gana subordinados, la importación de directorio, las opciones del asistente; la redirección propia de Visio
  no se ejecuta: sus conectores se pegan a los puntos de conexión Top y Bottom, donde los nuestros se pegan a
  toda la forma, así que Visio los redirige cuando se mueve una posición.

## Organigrama y miniaturas de plantillas, 2026-10-30 {#org-chart-and-template-thumbnails-2026-10-30}

- **Datos de posición.** Las posiciones de Organization Chart llevan las filas Shape Data de organigrama de Visio
  (Department, Telephone, Name, Title, Email con la etiqueta E-Mail), con los nombres y el orden de filas de los maestros
  Executive, Manager, Position y Assistant Belt leídos mediante COM de ORGCH_M.VSTX.
  Visio 16 abrió un organigrama generado con un subordinado añadido y leyó las 5 filas en cada
  posición y ambos extremos de cada conector pegados a las posiciones correctas (solo lectura).
- **Pestaña Org Chart.** Contextual, junto a la pestaña de formato mientras hay una posición seleccionada: Subordinate,
  Coworker y Assistant (un conector pegado, las filas Shape Data y una redisposición del árbol en un solo paso
  de deshacer), Delete Position (sus conectores se van, sus subordinados pasan a su jefe) y Layout (la
  disposición jerárquica del área de geometría). Entonces las posiciones eran rectángulos simples; la sección anterior las sustituyó.
- **Miniaturas de plantillas.** Cada mosaico de New muestra su plantilla dibujada por el renderizador de páginas del visor
  (la plantilla se construye, analiza y exporta como SVG estático), no una imagen almacenada.

## Segunda oleada de paridad, 2026-10-30 {#parity-wave-two-2026-10-30}

El objetivo es ahora el Visio actual de Microsoft 365. Los pendientes abiertos están en `docs/project/parity-checklist.md`.

- **Organigramas multifuncionales.** Seis ediciones de calles (`create-swimlanes`, `insert-swimlane`,
  `delete-swimlane`, `resize-swimlane`, `insert-separator`, `set-swimlane-options`) sobre una función pura
  de apilado (`swimlane-stack.ts`) compartida por el núcleo y el planificador de la interfaz, y la pestaña contextual
  Cross-Functional Flowchart junto a la pestaña de formato. Visio 16 abrió la plantilla generada y
  un archivo editado en solo lectura mediante COM sin reparación e informó del marco y de las calles como
  contenedores. La propia plantilla CFF de Visio (solo lectura) usa los maestros ocultos CFF Container, Swimlane List y
  Phase List con relaciones de lista `DEPENDSON`; nosotros escribimos contenedores simples, de modo que los comandos de calles
  de Visio no reconocen los nuestros. Mover un miembro de contenedor de plantilla ya no activa la
  protección de dependencias de página: una fórmula Relationships `SUM(DEPENDSON(...))` no lee ninguna celda de miembro.
- **Conectores guardados por Visio.** Los dibujos hechos en Visio mediante COM (pegado, AutoConnect, cruces,
  un extremo libre) son archivos de prueba; tras mover formas, volver a pegar y arrastrar extremos, las posiciones de los extremos de conectores
  del núcleo son iguales a las del propio Visio (`edit-connector-visio-native.test.ts`). El pegado
  de forma completa `ToCell="PinY"` de AutoConnect ahora se acepta.
- **Pestañas contextuales.** Picture Format, Container Format (Fit to Contents, Select Contents, Disband)
  y Chart Design (Edit Chart, Edit Data, Format Chart) comparten un mismo mecanismo con Shape Format.
- **Esquemas de tema.** Fonts, Effects y Connectors se aplican por separado y cada submenú marca el
  esquema actual. El texto con tema usa la fuente secundaria del tema, como hizo Visio 16 con un tema integrado
  mediante COM. Los temas integrados llevan un ID de esquema de fuentes en la extensión propia de Visio, y cada uno ahora
  define un efecto de tema, de modo que las formas con estilo rápido en una página con tema pueden mostrarlo.
- **PDF vectorial.** Las páginas se convierten a partir de la exportación SVG estática: trazados, guiones, puntas de flecha,
  recortes rectangulares, imágenes y texto de fuentes estándar que `pypdf` (estricto) analiza y
  `pdftotext` extrae. Los efectos degradados y los respaldos de imagen se informan por página.

## Oleada de paridad, 2026-10-30 {#parity-wave-2026-10-30}

Seis incrementos llegaron juntos; el remanente abierto de cada uno está en
`docs/project/parity-checklist.md`.

- **Tipos de paquete.** `.vsdm`, `.vstx` y `.vstm` se abren como dibujos, `.vssm` por sus maestros. Una
  edición conserva byte por byte un proyecto VBA declarado, su relación y tipo de contenido, y nunca
  lo ejecuta; una plantilla se guarda como un dibujo del mismo tipo (`TEMPLATE_SAVED_AS_DRAWING`); una
  firma estándar (`_xmlsignatures/`, relación de origen raíz) se elimina con
  `SIGNATURE_REMOVED`. La eliminación lee las partes mediante el lector de paquetes acotado, de modo que los
  límites de entrada se aplican primero. Una relación de firma en otro lugar, o un proyecto VBA no declarado, siguen
  rechazando la edición. Sin comprobación nativa de un `.vsdm` editado.
- **Plantillas nuevas.** Blank Drawing, Basic Flowchart, Cross-Functional Flowchart y Basic
  Organization Chart se generan con los escritores existentes y los maestros integrados. Visio 16
  abrió las tres mediante COM sin aviso de reparación, con los recuentos de formas esperados (9, 14,
  11). Las calles son formas simples en un contenedor, no el maestro de calles de Visio.
- **Colores de tema.** Design > Variants > More > Colors escribe `ColorSchemeIndex` (y las
  cachés de variante y color) y deja las selecciones de efecto, conector y fuente. Visio 16
  abre un dibujo Harbor con colores Ember y conserva 1004/1002/1002/1002; no se observó si Visio
  pinta entonces Ember en formas con estilo rápido (la muestra usa rellenos explícitos).
- **Pestaña Shape Format.** Contextual, mostrada mientras hay formas seleccionadas, con Shape Styles, WordArt
  Styles (deshabilitado con un motivo), Arrange y Size. Sus controles son los constructores de Home reutilizados,
  con su estado reflejado desde Home (`viewer-contextual-tabs.ts`). Las especificaciones de navegador que direccionan
  un comando una sola vez ahora se limitan a las pestañas no contextuales.
- **Arrastre de pestañas de página.** Arrastre con puntero con umbral, un marcador de inserción y Escape, mediante la
  edición `reorder-page` existente (un solo paso de deshacer); las páginas de fondo solo se mueven entre sí. El
  arrastre se comparte con las pestañas de hoja de Excel (`src/ui/src/chrome/tab-drag.ts`).
- **InfiniteLine.** Se dibuja como un trazo abierto recortado a la página a través de cada transformación
  ancestral. Las vistas previas de plantilla usan los límites de página del propio maestro, o un cuadro de forma local cuando
  faltan las dimensiones de página. Un archivo de prueba sintético de Visio 16 cubre líneas diagonales, horizontales y verticales;
  las pruebas del núcleo también cubren grupos transformados y límites de maestro independientes, y los seis
  bindings de navegador comprueban las vistas previas dibujadas (`stencil-infinite-line.spec.ts`).

## Cambio de tamaño proporcional, 2026-10-30 {#proportional-resizing-2026-10-30}

Arrastrar un controlador de esquina ahora conserva las proporciones de la forma, y Mayús las conserva
en todos los controladores, como describe la
[guía de cambio de tamaño](https://support.microsoft.com/en-us/visio/resize-a-shape) de Microsoft
para Visio. El eje que más cambió fija la escala; un arrastre lateral con Mayús hace crecer el
otro eje respecto a su centro (ancla 0.5). La misma regla se aplica al rectángulo circundante
de una selección múltiple y a los grupos locales planos. La proporción sobrevive al mínimo de
1/16 de pulgada.
Los controladores laterales sin Mayús siguen cambiando una sola dimensión. La regla vive en el núcleo
(`visioResizeKeepsProportions`, `visioProportionalSize` en
`src/core/visio/ui/shape-resize.ts`), de modo que cada binding la obtiene del elemento
compartido del visor.

No establecido: una comparación nativa del propio gesto (COM no puede manejar un arrastre
de controlador, y no se permiten pulsaciones de teclas en un Visio visible aquí), Ctrl y
Alt durante un cambio de tamaño, y las sugerencias de alineación o de coincidencia de tamaño al redimensionar.

Verificación: pasan las pruebas de la interfaz del núcleo de Visio (270) y las pruebas de la interfaz de Visio (1,329), y
las especificaciones de navegador de cambio de tamaño, cambio de tamaño de selección, de grupo, de plantilla y móviles pasan en
las seis demos (26 pruebas).

## Cambio de tamaño de grupos locales planos, 2026-10-28 {#flat-local-group-resizing-2026-10-28}

Un grupo local plano seleccionado ahora tiene ocho controladores de cambio de tamaño. Sus miembros ordinarios,
alineados a los ejes, pueden escalar con el grupo o conservar su tamaño mientras sus
posiciones escalan, según los valores locales constantes de ResizeMode (0 hereda, 1
reposiciona, 2 escala). El padre puede estar girado o reflejado; se conservan los pines locales
descentrados, los miembros reflejados y las escalas de dibujo. Un gesto previsualiza un
marco sin cambiar el origen y luego confirma una única transacción deshacible.

El escritor reutiliza la geometría de cambio de tamaño anclado y el evaluador de fórmulas existentes.
Las transformaciones literales de miembros adquieren fórmulas proporcionales del padre. Las fórmulas propias y
protegidas se conservan solo cuando la evaluación demuestra la pose final solicitada.
La misma prueba comprueba bloqueos de tamaño, posición y proporción y las cachés afectadas.
Las comprobaciones de dependencias de paquete y estilo incluyen las escrituras de hijos incluso antes de que existan fórmulas
de escalado, incluido un grupo creado antes en la misma transacción.

Este subconjunto excluye grupos anidados, miembros girados, miembros de plantilla, pegado,
pertenencia a capas, fórmulas no admitidas y ResizeMode de nivel de página distinto del predeterminado.
El cambio de tamaño de grupo sin ancla, los volteos de grupo y los grupos en un cambio de tamaño de multiselección
siguen sin admitirse. La semántica general de grupos de Visio y la aceptación nativa en escritorio
siguen abiertas; los archivos de prueba generados y los flujos de navegador no son evidencia de paridad.

La [referencia de ResizeMode](https://learn.microsoft.com/en-us/office/client-developer/visio/resizemode-cell-shape-transform-section) de Microsoft
define los valores de modo que usa esta implementación.

Verificación: pasaron 4,256 pruebas del núcleo de Visio (200 omisiones opcionales) y 1,323 pruebas de la
interfaz de Visio (ocho omisiones opcionales). Pasaron las comprobaciones de tipos estrictas del núcleo, la interfaz y el visor,
las compilaciones del núcleo y la interfaz, y las comprobaciones de lint y formato del código modificado. Doce flujos de navegador
pasaron en vanilla, React, Vue, Angular, Svelte y Solid, cubriendo
el cambio de tamaño de grupos y multiselecciones, la cancelación, el historial, guardar y reabrir y
el desagrupado. La prueba de grupo selecciona el grupo reabierto mediante su objetivo de teclado
porque el centro del cuadro delimitador puede ser espacio SVG vacío. No se ejecutó aceptación nativa de Visio,
repetición del consumidor empaquetado ni el script `verify` para este incremento.

## Cambio de tamaño de multiselección, 2026-10-28 {#multi-selection-resize-2026-10-28}

Dos o más formas locales ordinarias seleccionadas y alineadas a los ejes ahora comparten ocho controladores
de cambio de tamaño. Arrastrar escala sus tamaños y separación a la vez, fijando el
borde o esquina opuestos de la selección. Se admiten reflejos, pines locales descentrados y escalas
de dibujo. Cruzar un controlador opuesto limita la escala común para
conservar el tamaño mínimo de cada miembro, sin introducir un volteo. Un arrastre produce una transacción
de origen y un paso de deshacer; la selección persiste con deshacer y rehacer.

El contenido guardado no cambia durante la vista previa del marco. Los gestos cancelados o obsoletos
descartan la vista previa. Un miembro protegido rechaza todo el lote, y
el núcleo comprueba cada pose final prometida antes de que el historial acepte el resultado:
las fórmulas entre formas no deben cambiar en silencio un miembro anterior tras su comando.

El plan y la validación de geometría viven en el núcleo. La interfaz compartida pinta el marco y
confirma el lote para los seis bindings. Esto reutiliza la geometría compartida de cambio de tamaño que ya tiene
PowerPoint, con mínimos independientes por eje; ningún algoritmo se copió a un visor ni a un
binding.

Este es un subconjunto de edición acotado, no paridad nativa con Visio. Las selecciones mixtas con
formas giradas, grupos locales, instancias de plantilla, capas o conectores unidos
no reciben controladores de multiselección. El comportamiento de selección única sigue disponible
bajo sus reglas de admisión existentes. El cambio de tamaño de grupos en general, los modificadores y el ajuste de cambio de tamaño,
y las comparaciones nativas de multiselección siguen abiertos. Microsoft Visio no está
registrado en la máquina usada para este incremento, así que los archivos de prueba de ida y vuelta generados y
de navegador no establecen equivalencia con el escritorio.

Verificación: pasaron 6,873 pruebas de geometría compartida y de Visio (200 omisiones opcionales) y
1,343 pruebas de interacción compartida y de la interfaz de Visio (ocho omisiones opcionales). Pasaron las comprobaciones de tipos y compilaciones del núcleo y la interfaz,
el `check` completo del visor y su comprobación de tipos final, incluidas las especificaciones de navegador.
La suite principal de navegador pasó 227 pruebas (715 casos de archivos de prueba opcionales omitidos), incluido el nuevo flujo
en las seis demos; las 36 pruebas de navegador de componentes de framework también pasaron. La nueva prueba de navegador se corrigió
para admitir el redondeo de coordenadas del puntero, comparar los guardados con la vista previa medida
y esperar al worker de edición antes de exportar el origen para inspeccionarlo.
Los nueve tarballs del workspace pasaron la instalación limpia de consumidor, las declaraciones y
las comprobaciones de worker, y su consumidor de navegador empaquetado pasó en los seis
frameworks. Esa última etapa se ejecutó mediante `test:packages:workspace` tras regenerar
el archivo de prueba del consumidor que había quitado la comprobación anterior de paquetes del registro.

## Arrastre preciso de formas y geometría compartida, 2026-10-28 {#precise-shape-dragging-and-shared-geometry-2026-10-28}

Mover formas ahora admite Alt para omitir el ajuste, Mayús para restringir el movimiento a
un eje de la página, y Alt+Mayús a la vez. Los modificadores se leen en cada vista previa y
de nuevo al soltar. Un arrastre restringido solo muestra sugerencias en su eje de movimiento y
no se puede sacar del eje mediante el ajuste a la cuadrícula o a formas. El ajuste a la cuadrícula sigue a Snap &
Glue independientemente de la visibilidad de View > Grid. Esto sustituye la limitación
de cuadrícula oculta de la entrada del 2026-10-10 más abajo.

El lote con respaldo de origen existente gestiona una o varias formas seleccionadas, el historial,
la retención de selección y los fallos de protección. Este incremento cambia el movimiento del cuerpo de la forma;
los modificadores de extremo de conector, cambio de tamaño y rotación conservan su comportamiento anterior. La coincidencia
de tamaño de Dynamic Grid, la cobertura completa de destinos de ajuste y la equivalencia de interacción nativa siguen
abiertas.

El ayudante de restricción de relación de aspecto de PowerPoint y sus pruebas ahora viven en la geometría compartida
del núcleo, con reexportaciones compatibles en la interfaz. Esa extracción no declara ninguna nueva capacidad de cambio de tamaño de Visio.
Véase `docs/project/parity-checklist.md` en la raíz del repositorio para los
huecos abiertos actuales entre productos.

Verificación: pasaron 4,209 pruebas de geometría de Visio y del núcleo (200 omisiones opcionales) y
1,359 pruebas de interacción compartida de la interfaz de Visio y PowerPoint (ocho omisiones opcionales).
Las regresiones finales de validación de coordenadas y modificadores también pasaron tras los
últimos cambios de código. Pasaron las comprobaciones de tipos estrictas del núcleo y de ambas interfaces, las compilaciones del núcleo y la interfaz, las comprobaciones de lint y formato de los archivos modificados
y el comando `check` completo del visor. La suite principal de navegador
pasó 221 pruebas (715 casos opcionales omitidos), incluido el flujo actualizado
en las seis demos. Las 36 pruebas de navegador de componentes nativos pasaron en una última
ejecución en serie; las ejecuciones concurrentes anteriores tuvieron fallos intermitentes de carga, historial y tema.
Estos componentes de navegador son controles nativos del framework, no Microsoft Visio en sí.
Los nueve tarballs del workspace pasaron la instalación limpia de consumidor, las declaraciones y
las comprobaciones de worker; su consumidor de navegador empaquetado montó los seis frameworks y
verificó la selección, la duplicación, las transacciones del portapapeles y las ediciones guardadas del worker.
No se ejecutó ningún nuevo oráculo de escritorio de Microsoft Visio para este incremento.

## Formato de saltos de conectores y conservación en la impresión, 2026-10-12 {#connector-jump-formatting-and-print-preservation-2026-10-12}

Page Setup ahora incluye controles de Layout y Routing para la ubicación, el estilo
y la dirección horizontal/vertical de los saltos. Los cambios se guardan como una sola transacción deshacible.
Las anulaciones guardadas de estilo y dirección del conector siguen la herencia del maestro y
anulan los ajustes de página en el lienzo y en la salida SVG. Las instantáneas de impresión ahora conservan
la información de ruta, pegado y diseño de página necesaria para mantener esos saltos.

La enumeración nativa de estilo de página queda corregida: 0 y 1 son Arc, 2 es Gap, 3 es Square
y de 4 a 9 son de dos a siete lados. El código anterior interpretaba estos valores como
una lista de estilos basada en cero y rechazaba el 9. Las correspondencias siguen la
[referencia de LineJumpStyle](https://learn.microsoft.com/en-us/office/client-developer/visio/linejumpstyle-cell-page-layout-section) de Microsoft.

Las pruebas del núcleo cubren las anulaciones en caché y heredadas, guardar y reabrir la dirección de página,
los valores de estilo nativos y la dirección con geometría reflejada o invertida. Las pruebas de la interfaz
cubren el cuadro de diálogo, deshacer/rehacer y las instantáneas de impresión, incluidos los conectores pegados
sin metadatos de ruta explícitos. Una prueba real de Chromium cubre la nueva pestaña,
el valor nativo de Gap, las direcciones guardadas, el historial y la geometría de impresión coincidente.

La política, el estilo y las direcciones de los saltos de conectores ahora se pueden editar en Format Shape.
El renderizador de políticas coincide con 125 casos SVG medidos de Visio 16, incluidos los conflictos
entre anulaciones de conectores. Visio nativo reabrió los cuatro ajustes editados.

Los anchos de los saltos ahora usan los factores horizontal/vertical guardados, el espaciado de enrutamiento y la
escala del dibujo, coincidiendo con 68 mediciones nativas de Visio 16. Page Setup también expone
los porcentajes de tamaño. Otras 160 observaciones nativas establecen el tamaño y la política por eje predominante
para las líneas rectas inclinadas y confirman que los conectores curvos omiten
los saltos. Los empates exactos de 45 grados y la cronología del enrutamiento siguen limitados.

Los conectores rectos nativos guardados almacenan en caché los saltos en filas Geometry. Las filas simples admitidas
ahora se actualizan al guardar además de al mostrarse; la aceptación nativa de reapertura y SVG cubre
saltos desactivados, huecos, arcos mayores y dirección invertida. La correspondencia del barrido de ArcTo con y hacia arriba
queda corregida. Los metadatos de fila desconocidos y las referencias de fórmula de geometría conservan
su caché con un diagnóstico, y los ajustes de salto sin cambios no la reescriben.
Véanse `scripts/office/visio/visio-line-jump-acceptance.ps1` y la evidencia en
`src/core/visio/__fixtures__/native-line-jumps.md`.

Estos cambios no establecen paridad visual nativa con Visio. La entrada siguiente registra el estado anterior del
2026-10-10; sus controles de dirección/estilo que faltaban quedan sustituidos aquí.

## Saltos de línea, Ruler & Grid, Snap & Glue y una leyenda horizontal, 2026-10-10 {#line-jumps-ruler-grid-snap-glue-and-a-horizontal-legend-2026-10-10}

Cuatro comandos que se mostraban deshabilitados ahora funcionan, cada uno como una edición deshacible del
dibujo:

- Design > Connectors > Show Line Jumps. Los conectores que se cruzan se dibujan con
  un salto, según LineJumpCode de la página (ninguno, líneas horizontales, líneas verticales,
  última o primera mostrada) y LineJumpStyle (arco, hueco, cuadrado, de dos a siete
  lados), en pantalla y en la exportación SVG. El conmutador escribe LineJumpCode 1 o 0.
  Una página sin las celdas salta sobre las líneas horizontales con arcos, como se
  registró en Visio 16.
- View > Show > Ruler & Grid (el iniciador del grupo). Subdivisiones de la regla y
  punto cero, y el espaciado de la cuadrícula (Fine, Normal, Coarse, Fixed), espaciado mínimo
  y origen, por eje, guardados como celdas PageSheet. La cuadrícula del lienzo, Snap
  to Grid y las reglas los siguen.
- View > Visual Aids > Snap & Glue (el iniciador del grupo). Si el ajuste y el
  pegado están activos y las listas Snap to y Glue to, guardadas como
  DocumentSettings del dibujo.
- Data > Insert Legend > Horizontal.

Un dibujo escrito con estas ediciones se abrió en Visio 16, que leyó de vuelta cada
celda y ajuste con los valores guardados y volvió a guardar el archivo.

No coincide, o es aproximado:

- Solo los conectores enrutables o pegados con segmentos rectos saltan o reciben saltos;
  los conectores curvos y las líneas dibujadas con la herramienta Line no. El ancho del salto
  es una estimación (el tamaño base de Visio no está documentado), y "last routed line"
  se trata como última mostrada. Las celdas de salto por conector (ConLineJumpCode,
  ConLineJumpStyle, ConLineJumpDirX/Y) no se leen, y el cuadro de diálogo Layout & Routing
  sigue sin tener página de saltos de línea.
- Los pasos de la cuadrícula variable al 100% (1/4, 1/2 y 1 pulgada para Fine, Normal y
  Coarse) se leen de la ventana de Visio. Las reglas Normal y Coarse muestran la mitad
  y la cuarta parte de las subdivisiones, lo cual es una regla de este editor.
- Snap & Glue actúa sobre Snap (cuadrícula y guías), Glue y Glue to connection
  points. Las demás opciones se guardan solo para Visio, y el cuadro de diálogo lo indica.
  Los significados de bits siguen las enumeraciones VisSnapSettings y VisGlueSettings de Visio
  y no se comprobaron frente al cuadro de diálogo de Visio casilla por casilla. Snap to
  Grid sigue necesitando View > Grid activado, mientras que Visio también ajusta a una cuadrícula oculta. View
  > Dynamic Grid sigue siendo un conmutador por visor y no escribe
  > DynamicGridEnabled; la pestaña Advanced (fuerza de ajuste, extensiones, ángulos) no
  > está construida.

Siguen deshabilitados, con una frase simple cada uno:

- Aún no construido: Review > Check Accessibility (no se registró cómo guarda Visio el texto alternativo de una forma,
  así que no hay una edición Alt Text honesta con la que emparejarlo),
  la pestaña Tabs del cuadro de diálogo Text, Data Graphics Position, Configure y Auto Space,
  Data Graphic Fields, Advanced Data Graphics y Link Data.
- Sin datos ni códec incluidos: Review > Thesaurus y CAD Drawing.
- No es posible en un editor de navegador: SharePoint Workflow, New Window, Arrange
  All, Cascade, Switch Windows, Macros, Add-Ons e Ink.

## Grupos de plantillas y sus partes, 2026-10-10 {#stencil-groups-and-their-parts-2026-10-10}

Las formas de plantilla que son grupos (Can, Cube y Pyramid de Visio, la mayoría de las formas de
red y de personas) se editan igual que las formas de plantilla sueltas. Lo que se guarda se grabó
desde Visio 16 (`scripts/office/visio/record-visio-group-instance.ps1`) y coincide con él celda
por celda para Can, Cube y la Pyramid anidada; los archivos guardados aquí se reabren en Visio
con todas las partes aún enlazadas a su maestro.

- Los tiradores de tamaño, Size & Position, el arrastre, el desplazamiento fino, Rotate y Flip funcionan en
  un grupo de plantilla; sus partes lo siguen mediante las fórmulas del maestro.
- El formato de relleno, línea y texto de un grupo llega a todas las partes, como hace la cinta de
  Visio. Una parte cuyo maestro calcula su propio color (las caras sombreadas del
  Cube) lo conserva.
- Un segundo clic dentro de un grupo seleccionado subselecciona una parte: admite formato de relleno,
  línea y texto y su propio texto. Su tamaño y su posición siguen siendo los
  del grupo.
- Un maestro con varias formas de primer nivel se suelta desde el Document Stencil como un solo
  grupo, igual que en Visio.

Se siguen rechazando, cada caso con una frase clara:

- Cambiar el tamaño de un grupo en el que una de las partes conserva un tamaño propio (Visio escala
  esa parte; esa escala no se reproduce). Aun así se mueve y se gira.
- Un grupo que contiene una imagen, o una forma añadida a él en la página.
- Mover o cambiar el tamaño de una parte por sí sola; rellenar una parte cuyo maestro protege su
  relleno.
- No se suelta un maestro cuyas formas de primer nivel están giradas o volteadas.
- El formato de texto solo llega a las partes que ya contienen texto; Visio también
  guarda el estilo en las partes sin texto.
- Los grupos dibujados en la página (no desde una plantilla) aún se mueven pero no cambian de tamaño.

## Formas que se dimensionan a partir de su texto, 2026-10-10 {#shapes-that-size-themselves-from-their-text-2026-10-10}

Una forma cuyo tamaño sigue a su texto ahora lo sigue también aquí: un cuadro de texto cuya
altura es `TEXTHEIGHT(TheText, Width)`, una etiqueta tan ancha como `TEXTWIDTH(TheText)`
y el Resize with Text de las formas de diagrama de flujo. Tras editar el texto, cambiar la fuente, el tamaño o
el peso, cambiar un bloque de texto o redimensionar, el tamaño y todo lo que
se deriva de él (pin, bloque de texto, geometría, puntos de conexión, las celdas de menú
que muestran u ocultan Resize with Text) se calcula de nuevo, y los conectores pegados a
la forma se vuelven a trazar. En una forma de plantilla, los valores nuevos se guardan como
cachés de las fórmulas del maestro, que siguen vigentes.

Grabado desde Visio 16: TEXTWIDTH es la línea más ancha según los anchos de avance propios de la fuente,
sin hinting ni kerning, más el avance de un espacio y
los márgenes izquierdo y derecho. TEXTHEIGHT es el 120 % del tamaño de fuente por línea
(o el interlineado propio del párrafo) más los márgenes superior e inferior, con ajuste de línea
al ancho dado menos los márgenes laterales.

Medido frente a 192 cadenas grabadas (Calibri, Arial y Segoe UI, normal y
negrita, de 8 a 24 pt, con y sin márgenes): todos los anchos quedan a menos de 0,011 pt de
los de Visio. De 960 alturas con ajuste de línea, 948 son iguales y 12 quedan sin decidir. En una
forma Process de diagrama de flujo que Visio agrandó para una etiqueta larga, reducirla y
volver a escribir la etiqueta escribe los mismos valores en caché que escribió Visio, celda por
celda. Cuatro dibujos guardados aquí (11 pt, normal y negrita) se reabrieron en Visio con
la altura que el propio Visio calcula.

Se mantienen con el tamaño guardado, con una nota en los diagnósticos de la edición, en lugar de
escribir un tamaño dudoso:

- Una fuente que las mediciones no cubren. Integradas: Calibri, Calibri Light,
  Arial, Segoe UI y Times New Roman, normal y negrita, ASCII imprimible. En
  el navegador, otras fuentes instaladas, cursivas y otros caracteres se miden
  con las fuentes del navegador con una tolerancia del 1 %; una fuente que no está instalada
  nunca se mide. Esa vía del navegador no se ha comparado con Visio.
- Una fuente que no se conoce con certeza: una celda de fuente ausente, o una tomada del
  esquema de fuentes de un tema. Una fuente de tema donde no hay ningún tema de fuente seleccionado se resuelve
  a la fuente raíz No Style, como en Visio.
- Una línea que cabe o desborda por menos de la tolerancia (0,05 % con las
  tablas integradas).
- Párrafos con viñetas, y superíndice y subíndice, cuyo tamaño Visio toma de la fuente. Las
  versalitas, las mayúsculas y las iniciales en mayúscula se miden tal como se dibujan.
- Una fórmula de tamaño que necesita más que aritmética alrededor de las dos funciones de
  texto, otra forma cuyas fórmulas leen la forma redimensionada, y un conector
  pegado que no se puede volver a trazar.

Las líneas son aquellas con las que se pinta el dibujo (`layoutVisioText`), de modo que el espaciado de
párrafo, las sangrías, las tabulaciones y los saltos de línea siguen las grabaciones de Visio 16 de
`scripts/office/visio/record-visio-text-lines.ps1` (`text-lines-native.test.ts`). Mientras se escribe, solo crece el marco de edición (alrededor del
centro de la forma, o alejándose del borde al que está alineado el texto); la forma adopta
su nuevo tamaño cuando se guarda el texto.

## El conector Dynamic de Visio, 2026-10-10 {#visios-dynamic-connector-2026-10-10}

El conector propio de Visio es una forma de plantilla (una instancia de maestro). Hasta ahora toda
edición de él, o de una forma pegada a él, se rechazaba. Ahora se vuelve a trazar
como lo guarda Visio, grabado desde Visio 16 con
`scripts/office/visio/record-visio-instance-connector.ps1` y comparado celda por celda:

- Una forma pegada a un conector Dynamic se puede mover, redimensionar y girar,
  ya sea dibujada o de plantilla; el conector la sigue. En los casos
  grabados (un tramo a nivel, un codo, un tramo a plomo, una forma redimensionada y una girada,
  un extremo en un punto de conexión) el conector guardado es igual al de Visio.
- El conector admite Design > Connectors (ángulo recto, recto, curvo),
  se puede mover y muestra sus dos tiradores de extremo: arrastrar un extremo lejos lo despega
  como hace Visio, y soltarlo sobre una forma o un punto de conexión lo pega.
- La herramienta Connector y AutoConnect se pegan a las formas de plantilla, y las formas de plantilla
  formadas por una sola forma son obstáculos que un conector en ángulo recto rodea.
- Durante el arrastre, los vínculos de AutoConnect que usan `PinY` siguen la forma igual que
  los que usan `PinX`. Sin puntos de conexión en ninguna de las dos formas, los extremos
  flotantes pueden alinearse a lo largo de la altura compartida de dos lados enfrentados.
  `edit-connector-visio-native.test.ts` comprueba la vista previa frente a los extremos de
  AutoConnect registrados y `edit-stencil-connector.test.ts` cubre los extremos flotantes.
- En el ejemplo Order to delivery, mover Pick and pack, su carril Warehouse o
  todo el marco mantiene pegados los 36 extremos de conector tras guardar y reabrir.
  Mover el marco arrastra ambas listas, los cinco carriles, ambos separadores y los
  pasos, y deja la leyenda en su sitio. El bloque de título de la página de fondo
  también puede reutilizar un ID de forma al que hace referencia la página de primer plano al duplicar
  el título. Son recorridos de ida y vuelta del paquete en `edit-master-sample.test.ts`.
- El conector Dynamic del Document Stencil se puede soltar en la página: un
  conector con dos extremos libres, guardado como Visio guarda uno soltado.
- El lado que toma cada extremo sigue a Visio en las posiciones grabadas: recto
  entre lados enfrentados (con un quiebre cerca de la primera forma cuando no
  están a nivel), de lado y luego hacia arriba o abajo cuando las formas se solapan o
  casi se encuentran en altura, y en otro caso hacia arriba o abajo y luego entrando por el lado.
- Un conector Dynamic recto termina en el contorno de aquello a lo que está pegado (actualización 2026-12-29): el primero
  que encuentra la línea que pasa por el centro de la forma o del grupo, o el centro cuando no encuentra ninguno.
  Grabado para 31 tipos de forma y grupo en Visio 16 (`edit-straight-glue-native.test.ts`). Una
  esquina redondeada junto a una curva, o de un contorno con un `PolylineTo`, cuenta como recta, ya que aquí no se
  dibuja redondeada.
- Las formas dibujadas en un dibujo que tiene un extremo pegado a un punto de conexión
  de una forma de plantilla, o un conector con un extremo libre, se pueden volver a editar;
  las comprobaciones que protegen los valores guardados ya no se detienen en esas dos fórmulas.

Los archivos escritos así se reabrieron en Visio 16: todos los conectores conservaron
su maestro, su pegado y su trayecto.

Sigue siendo distinto o se rechaza:

- Cuando el trayecto simple está bloqueado, el enrutador compartido encuentra el desvío. Visio
  puede terminar en otro lado de la forma (en el desvío grabado termina en
  la parte superior de la segunda forma, este editor en su izquierda).
- Un extremo en un punto de conexión se aborda como un punto libre; Visio tiene en cuenta
  el lado en el que está el punto.
- Los conectores Dynamic alineados con los ejes usan extremos nativos de lados enfrentados y curvas de esquina
  de cinco controles y dos tramos. Diecisiete capturas nativas cubren los extremos, y diez dibujos
  editados se reabren en Visio. Los seis casos de esquina también coinciden en puntos de control y nudos;
  la colocación del texto coincide dentro de 0,0002 pulgadas. Una regresión en el navegador cubre la
  vista previa de arrastre de dos tramos, guardar y deshacer/rehacer. Los extremos girados o fijos y otras rutas conservan
  la aproximación general de una sola cúbica; las curvas cortas no admitidas pueden convertirse en tramos rectos.
- Los conectores Dynamic personalizados pueden expresar las mismas fórmulas de punto medio, extensión con signo y pin
  local con sumas, restas, duplicación o reducción a la mitad. El Document Stencil y el editor
  comprueban las expresiones de ShapeSheet con `connector-transform.ts`. Un ángulo
  neutro local o un volteo pueden permanecer. `edit-stencil-connector.test.ts` mueve una forma pegada a través de
  un codo y un tramo vertical, comprueba el maestro sin cambios y luego suelta otra instancia.
  La prueba usa un dibujo generado. Otras transformaciones, varias rutas, conectores que abarcan
  distintos grupos y estilos de enrutado no admitidos aún pueden impedir un reenrutado.
- Una forma colocable (ObjType 1: una forma de plantilla, o cualquier forma a la que se pega un conector)
  movida, redimensionada o girada sobre el trayecto guardado de un conector en ángulo recto ahora
  enruta ese conector a su alrededor, en la misma edición y el mismo paso de deshacer,
  tanto para conectores dibujados como para instancias del conector Dynamic de Visio (2026-10-15).
  Los conectores que no se pueden volver a trazar (un extremo protegido, una fórmula
  dependiente) se quedan como estaban. La vista previa del arrastre sigue redibujando solo los
  conectores pegados a las formas que se arrastran, de modo que el desvío aparece al soltar.
  Un conector no se vuelve a enderezar cuando la forma que forzó un desvío
  se aparta. Los saltos de línea en los cruces están en la primera sección de arriba.
- El conector soltado no se coloca en la capa Connector que añade Visio.
- Duplicar o copiar un conector de plantilla se sigue rechazando.

## Comandos de forma completa en formas de plantilla, 2026-10-10 {#whole-shape-commands-on-stencil-shapes-2026-10-10}

Una forma soltada desde una plantilla (una instancia de maestro) ahora admite los comandos que
actúan sobre la forma entera, y sigue siendo una instancia de su maestro tras cada uno.
Lo que se guarda se grabó desde Visio 16 (`scripts/office/visio/record-visio-instance-shape.ps1`
en el núcleo); eliminar, duplicar, traer al frente, asignar a capa y reemplazar
el maestro se comparan con esas grabaciones celda por celda, y todos los archivos
escritos en las comprobaciones se reabrieron en Visio 16 con los maestros, tamaños y
pegados esperados.

- Delete elimina la forma y deja su maestro en el Document Stencil. Un
  conector de una plantilla (el conector Dynamic de Visio) que estaba pegado a ella
  mantiene su extremo donde estaba y pierde el pegado, como en Visio. Eliminar un conector
  así también funciona.
- Duplicate (Ctrl+D), Copy, Cut y Paste copian la forma como una instancia del
  mismo maestro. Un conector pegado al original se queda con el original.
- Bring to Front, Send to Back y las formas de un paso funcionan en una forma de plantilla,
  y en una forma dibujada que está entre formas de plantilla, grupos o imágenes.
- Assign to Layer escribe la pertenencia en la forma de plantilla.
- Group admite formas de plantilla que no tienen ningún conector pegado. El grupo
  se puede mover, girar y desagrupar; un grupo creado por Visio también se desagrupa.
- Change Shape en una forma de plantilla lista las otras formas del Document
  Stencil y convierte la forma en una instancia de la elegida. Conserva su
  posición, su tamaño propio si lo tiene, su texto, formato y capas.
- Mover, redimensionar o girar una forma de plantilla en una capa bloqueada lo rechaza
  el núcleo además de mostrarse atenuado.

Antes de esto, cualquier dibujo hecho en Visio rechazaba Duplicate, Copy, ordenar,
Group y los cuadros de texto nuevos de plano, porque todo maestro de plantilla lleva
fórmulas que el editor trataba como inseguras (`SETATREF`, `SHAPETEXT`, una búsqueda de
contenedor). Ahora solo se rechazan por lo que pueden alterar: una función que el
editor no conoce, una referencia construida a partir de texto, o una búsqueda de contenedor cuando
la forma en cuestión es a su vez un contenedor.

Se siguen rechazando, con un motivo claro:

- Agrupar una línea de una plantilla cuyo maestro no calcula la línea a partir de sus dos extremos. (Actualización
  2026-12-28: un conector pegado a una forma dentro de otro grupo se agrupa y conserva su pegado, y
  desagrupar un grupo suelta los conectores pegados al propio grupo, como en Visio.) (Actualización 2026-12-27: las demás líneas de una
  plantilla se agrupan. Sus extremos pasan a ser puntos del grupo y el resto se recalcula con las
  fórmulas propias del maestro; el trazado dibujado se compara antes y después, y una línea que se movería se
  rechaza. Un grupo guardado por Visio con una línea así, cuyo extremo libre vincula al tamaño del grupo, también se edita
  y se desagrupa.)
- Pegar una forma de plantilla en otro dibujo, o en otra página: el portapapeles
  necesita el mismo maestro y la misma configuración de página.
- Desagrupar un grupo al que está pegado un conector. (Actualización 2026-12-27: un grupo girado o volteado
  que contiene conectores se desagrupa como lo hace Visio 16, medido con
  `scripts/office/visio/record-visio-group-lines.ps1`: un conector en ángulo recto o curvo conserva su
  trayecto, su etiqueta queda derecha en el centro del recorrido, y una línea de plantilla se dibuja entre
  sus extremos con las fórmulas de su maestro. En un grupo así se siguen rechazando: un conector con saltos de línea,
  uno cuyos quiebres forman ángulo con la página y una curva que este editor no dibuja.)
- Change Shape cuando un conector está pegado a un punto de conexión de la forma,
  cuando un conector pegado tendría que seguir otro tamaño, o cuando la forma
  cambió a mano el contorno de su maestro. Una forma dibujada aún cambia a un contorno de Basic
  Shapes, no a un maestro; una forma de plantilla cambia a un maestro, no a
  un contorno.
- Duplicar una forma dibujada que tiene un conector pegado.

Distinto de Visio: Change Shape conserva el ID de hoja de la forma donde Visio
asigna uno nuevo; una forma de plantilla agrupada recibe una posición simple en el grupo
donde Visio escribe fórmulas que la escalan con el grupo; un conector
liberado conserva su código de enrutamiento.

## Fórmulas de color de tema, el panel Format Shape completo y la pestaña de color personalizado, 2026-10-10 {#theme-colour-formulas-the-full-format-shape-pane-and-the-custom-colour-tab-2026-10-10}

Lo que escribe cada muestra de las galerías Fill, Line y Font Color de Visio 16 se
grabó mediante UI Automation, y los selectores ahora hacen lo mismo:

- Una muestra de Theme Colors se guarda como la fórmula de Visio sobre el color resuelto:
  `THEMEGUARD(THEMEVAL("AccentColor"))` para una muestra base,
  `THEMEGUARD(MSOTINT(THEMEVAL("AccentColor"),80))` para una más clara y un
  porcentaje negativo para una más oscura. Aplicar un tema, cambiar su variante o
  borrarlo recalcula esos colores en la página, como hace Visio. Los archivos
  escritos así se abrieron en Visio 16 con las fórmulas intactas y los mismos
  colores que calcula Visio.
- La cuadrícula tiene las columnas de Visio (White, Black, Light, Dark, Accent 1-6) y su
  fila de siete colores de variante, con los Light y Dark propios del tema de la página. Un
  dibujo sin tema muestra los colores que Visio muestra ahí.
- More Colors es la pestaña Custom de Office (el `office-ui-color-custom` compartido): un
  cuadrado de matiz y saturación, un control deslizante de luminancia, Hex, y campos Red/Green/Blue y
  Hue/Sat/Lum.
- El panel de tareas Format Shape tiene Fill (ninguno o sólido, color, transparencia,
  patrón y fondo del patrón), Line (color, transparencia, ancho, guion,
  remate, redondeo, tipo y tamaño de flecha inicial y final) y Effects (sombra, resplandor,
  bordes suaves, reflexión). Los extremos de línea, el remate y el redondeo son propiedades nuevas de `format-shape`,
  guardadas como las guarda Visio. Los diálogos Fill & Line y Format Shape
  desaparecen: los comandos More Options y Options de los menús y el Format Shape del
  menú de la forma abren el panel en la sección correspondiente.

Sigue siendo distinto de Visio:

- El relleno degradado aparece en el panel pero está desactivado: los degradados se dibujan,
  pero no hay edición de paradas, ángulo ni tipo. Las líneas compuestas se dibujan pero, como el tipo de unión, el bisel
  y la rotación 3D, tampoco se ofrecen.
- Los tipos de flecha están numerados (Arrow 1 a Arrow 45) sin vista previa, y los patrones
  de relleno están numerados sin muestra.
- Visio también reescribe `FillBkgnd` con una fórmula `SHADE` cuando se elige un color
  de relleno; este editor deja el fondo como estaba.
- La fila Standard Colors es la de Office, no los diez ligeramente distintos de Visio.
- Los colores recientes duran la sesión de un visor; no se guardan con
  el dibujo.
- Format Painter sigue sin copiar puntas de flecha ni redondeo.
- Excel (cinta y Format Cells) y Word ya usan la misma cuadrícula de color
  compartida. PowerPoint todavía no: cada uno de sus cinco bindings de framework tiene su
  propio componente de cuadrícula de muestras.

Evidencia: `src/core/visio/theme-color-ref.test.ts` (fórmulas y colores
grabados, cambios de tema), `edit-formatting-line-ends.test.ts`,
`src/ui/src/form/color-custom.test.ts`, `color-grid.test.ts`,
`viewer-color-menus.test.ts`, `viewer-format-pane.test.ts`, y los flujos de trabajo
del navegador `color-picker.spec.ts`, `paint-properties.spec.ts` y
`themes-effects.spec.ts`.

## Maestros en el paquete, 2026-10-10 {#masters-in-the-package-2026-10-10}

Una forma arrastrada desde una plantilla integrada ahora es lo que es en Visio: una instancia
de un maestro que el dibujo lleva en su propio Document Stencil.

- La primera vez que se suelta un maestro integrado (Basic Shapes, Basic Flowchart Shapes,
  Miscellaneous Flowchart Shapes, Arrow Shapes) se copia el maestro al
  dibujo (`masters.xml`, una parte de maestro, relaciones y tipos de contenido,
  creados cuando el dibujo no tiene ninguno); las siguientes veces lo reutilizan. Un dibujo que
  ya tiene un maestro con ese nombre, como el Process propio de Visio, recibe una
  instancia de su propio maestro en lugar de un segundo.
- Los arrastres y la activación desde la ventana Shapes, Quick Shapes, AutoConnect y el dibujo
  de ejemplo añaden instancias. Change Shape en una forma de plantilla cambia su maestro
  y, según lo grabado desde Visio, conserva posición, tamaño, texto, formato y el
  pegado de forma completa, y renombra la forma según el nuevo maestro.
- Una instancia soltada se nombra como la nombra Visio (`Process`, luego `Process.7`),
  se une a las capas del maestro (la capa Flowchart se añade a la página para los
  maestros de diagrama de flujo) y hace crecer una página Auto Size.
- Los conectores se pegan a una instancia soltada y la siguen cuando se mueve o
  se redimensiona. Una instancia soltada de una sola forma conserva el tamaño de su maestro junto a su pin
  como cachés heredadas, la forma que guarda Visio para las celdas heredadas; una instancia
  con solo su pin, como una forma recién soltada en Visio, se lee a través de su maestro.
- Quick Shapes lista primero los maestros del propio dibujo. Una plantilla que el
  dibujo acopla y que no tiene equivalente integrado se lista por su nombre de archivo como
  no disponible. La plantilla que un dibujo acopla es la que se muestra; su Document
  Stencil se lista plegado.

Comprobado frente a Visio 16 mediante COM, oculto: el ejemplo y los dibujos con
instancias soltadas, redimensionadas, con otro estilo, conectadas y cambiadas se abren sin
reparación con todas las instancias enlazadas a su maestro, los maestros listados en el
Document Stencil, y nombres, capas y tamaños tal como se escribieron; un archivo que Visio volvió a guardar
se edita después aquí y la siguiente suelta reutiliza el maestro que Visio conservó. Visio
reescribe el final del `UniqueID` de un maestro, así que los nuestros se escriben con esa forma.

Límites:

- Los maestros son los contornos de este editor con los estilos predeterminados del dibujo: sin
  icono (Visio dibuja uno), puntos de conexión, Shape Data ni tiradores de control.
  El aspecto de tema de una forma soltada se guarda en la instancia, no en el maestro.
- Change Shape conserva el ID de la forma (Visio da a la forma cambiada uno
  nuevo). Ofrece las formas integradas y los otros maestros de una sola forma del
  Document Stencil, mediante una única edición del núcleo. Se rechaza mientras un conector esté
  pegado a uno de los puntos de conexión de la forma, y para grupos. Una forma con
  conectores pegados conserva el tamaño que muestra.
- Un conector no se puede pegar a una instancia de grupo; el rechazo lo indica.
- Los cuadros del ejemplo y las formas añadidas desde la ventana Shapes son instancias.
  Se eliminan, duplican, copian, ordenan, agrupan, redimensionan, formatean
  y conectan como las formas dibujadas (`sample-drawing-edits.test.ts`); los
  límites de esos comandos en formas de plantilla están en las secciones siguientes.
- No se asignan capas a las subformas de un maestro de grupo, y una capa de página
  bloqueada deja la forma soltada con la pertenencia heredada del maestro.

## Quick Styles, Themes y Variants en línea, 2026-10-10 {#inline-quick-styles-themes-and-variants-2026-10-10}

Home > Shape Styles > Quick Styles, Design > Themes y Design > Variants son
filas de mosaicos en la cinta con un botón More que abre la galería completa, como
en Visio. Son el `office-ui-gallery` compartido en su modo en línea. Un mosaico de
la fila se aplica al instante; la fila de Themes empieza en el tema de la página cuando eso
queda más allá de los primeros mosaicos, y una página sin tema muestra cuatro mosaicos de Variants vacíos y
desactivados.

La cinta no pliega sus grupos, así que el ancho del visor fija el número de
mosaicos: siete, seis y cuatro a 1860 px y más, bajando hasta dos cada uno, y los
botones desplegables con etiqueta de nuevo a 760 px y menos. No coincide: la
fila de Visio se desplaza con flechas arriba y abajo sobre el botón More, y su fila de Quick Styles
muestra los Variant Styles del tema; esta fila es la primera fila de Theme Styles.

## Grupos de la cinta plegables y la ventana External Data, 2026-10-10 {#collapsing-ribbon-groups-and-the-external-data-window-2026-10-10}

Una ventana demasiado estrecha para la cinta ya no la desplaza lateralmente bajo una
barra de desplazamiento. Los grupos se pliegan en un botón cada uno, desde la derecha (en Home:
Editing primero, Clipboard el último), y el botón abre los comandos del grupo en una
ventana emergente; Escape, un clic fuera o un comando elegido la cierra. Las pestañas de complementos del anfitrión
se pliegan igual. Por debajo de 761 px se usa en su lugar el diseño de teléfono (el desplegable
Tools) y nada se pliega. La ventana External Data es
ahora el panel de tareas compartido (título y botón de cierre), con el selector de conjuntos de registros
y los comandos de vínculo en una barra sobre la cuadrícula.

Sigue siendo distinto de Visio:

- Visio primero reduce los comandos grandes a pequeños y las galerías a menos
  columnas antes de plegar un grupo entero; aquí un grupo está completo o es un solo
  botón.
- La pestaña Home es más ancha que la de Visio (unos 1620 px frente a unos 1180 px), así que
  Editing ya se pliega en una ventana de 1600 px donde Visio todavía lo muestra.
- Las sugerencias de teclas no llegan a los comandos dentro de un grupo plegado.
- La ventana External Data está acoplada bajo el dibujo y no se puede flotar,
  redimensionar ni acoplar en otro lugar.

## Selector de color de Office y panel de tareas Format Shape, 2026-10-10 {#office-colour-picker-and-format-shape-task-pane-2026-10-10}

Home > Fill, Line y Font Color abren el selector de color de Office (el
`office-ui-color-grid` compartido) en lugar de una corta lista fija: Theme Colors (diez
columnas, cada una un color base sobre cinco variantes más claras y más oscuras, según la
regla de luminancia de Office), Standard Colors, No Fill o No Line, Recent Colors y More
Colors. More Colors es un diálogo con un campo hexadecimal y Red, Green y Blue; un
color personalizado se lista después en Recent Colors en todos los selectores durante la
sesión. Se marca el color actual de la selección.

El iniciador de Shape Styles abre un panel de tareas Format Shape en lugar de un diálogo:
Fill (No fill o Solid fill, color, transparencia) y Line (No line o Solid
line, color, transparencia, ancho, tipo de guion). Sigue a la selección y
cada cambio se aplica al instante como una edición `format-shape` deshacible por cada forma
seleccionada.

Límites, dichos con claridad:

- Reemplazado por la sección de arriba: las muestras de tema ahora se guardan como fórmulas
  de tema, la cuadrícula tiene las columnas de Visio, More Colors tiene la pestaña Custom, y
  el panel tiene patrones, extremos de línea, remate, redondeo y efectos.
- Los Recent Colors no se guardan con el dibujo ni entre sesiones, y
  no hay color de fuente Automatic.
- No se ha comparado con Visio píxel a píxel; el diseño del panel no se midió
  frente al de Visio.

Evidencia: `src/core/color/theme-palette.test.ts` (regla de variantes y colores
frente a las muestras de Office), `src/ui/src/form/color-grid.test.ts`,
`viewer-color-menus.test.ts`, `viewer-format-pane.test.ts`, y el flujo de trabajo
del navegador `e2e/visio/color-picker.spec.ts`.

## AutoConnect, 2026-10-10 {#autoconnect-2026-10-10}

View > Visual Aids > AutoConnect funciona y está activado por defecto, como en Visio. Con
la herramienta Pointer, al dejar el ratón o el lápiz sobre una forma bidimensional de primer nivel
se muestra una flecha fuera de cada lado. Al dejarlo sobre una flecha se abre una minibarra de herramientas con
las primeras cuatro Quick Shapes de la plantilla actual (la plantilla abierta en último lugar en
la ventana Shapes, y si no, Basic Shapes). Al elegir una se añade en esa dirección
y se pega un conector en ángulo recto desde el origen hasta ella; la forma, su estilo de tema
y el conector son un solo paso de deshacer. Hacer clic en la propia flecha conecta
con la forma vecina a la que apunta, o añade la primera Quick Shape cuando no hay
ninguna forma allí.

El espaciado se grabó desde Visio 16 mediante `Shape.AutoConnect`: el hueco entre
los dos lados enfrentados es el "space between shapes" de la página (0,375 pulg. en un dibujo
nuevo), y un lugar que ya está ocupado avanza una forma y un hueco (hacia
la derecha para arriba y abajo). El enrutador en ángulo recto del núcleo ahora comparte el espacio
entre dos lados enfrentados cercanos, de modo que el conector a través del hueco es un solo tramo.

Distinto de Visio:

- El hueco es siempre de 0,375 pulg.; no se lee el AvenueSizeX/Y propio de la página.
- Un vecino es la forma conectable más cercana a menos de 2 pulg. de ese lado que
  se solapa con el origen a lo largo de la dirección. La regla de Visio no está documentada y
  no se midió.
- Las flechas se muestran sin el breve retardo de hover de Visio, y no hay vista previa en vivo
  de la forma antes de añadirla.
- Las instancias de plantilla (formas enlazadas a un maestro), los grupos y los conectores no tienen
  flechas, porque el núcleo todavía no puede pegarse a ellos.
- Las flechas son una ayuda para ratón y lápiz. El tacto y el teclado no las muestran; la
  herramienta Connector cubre ambos.
- Tras añadir, la forma nueva y su conector quedan ambos seleccionados; Visio
  selecciona solo la forma nueva.

Evidencia: `src/core/visio/ui/auto-connect.test.ts`,
`src/ui/src/visio/viewer-auto-connect.test.ts` y `e2e/visio/auto-connect.spec.ts`
en las seis demos de framework.

## Document Stencil y las plantillas propias del dibujo, 2026-10-10 {#document-stencil-and-the-drawings-own-stencils-2026-10-10}

La ventana Shapes ahora sigue al dibujo abierto, como la de Visio:

- Un dibujo con maestros los lista primero como su Document Stencil, cada uno dibujado a partir de
  su propia geometría de maestro (sin texto) y nombrado por su Name o NameU.
  Arrastrar uno a la página, o activarlo, añade una instancia de maestro real:
  una forma que nombra el maestro y lleva solo su pin, que es lo que Visio
  escribe para una suelta. Un maestro de grupo recibe una subforma por cada subforma del maestro.
  La página gana su relación con la parte del maestro cuando no tiene ninguna.
- Las plantillas que un dibujo acopla (las ventanas Stencil de `visio/windows.xml`)
  se abren con él: Basic Shapes, Basic Flowchart Shapes y Arrow Shapes sustituyen
  a los archivos de plantilla `BASIC`, `BASFLO` y `ARROWS` de Visio. La primera plantilla
  que acopla el dibujo es la que se muestra (su Document Stencil cuando no acopla
  ninguna de ellas); las demás empiezan plegadas. El diagrama de flujo de ejemplo acopla Basic
  Flowchart Shapes.
- Basic Flowchart Shapes tiene los catorce maestros de Visio, con sus nombres, orden y tamaños
  de suelta (Process, Decision, Subprocess, Start/End, Document, Data, Database,
  External Data, Custom 1 a 4, On-page reference, Off-page reference). Los
  demás contornos de diagrama de flujo pasaron a Miscellaneous Flowchart Shapes.

Comprobado frente a Visio 16 mediante COM, oculto: los nombres y tamaños de los maestros de la plantilla;
que los dibujos con instancias soltadas por este editor (un maestro de una sola forma
y uno de grupo) se reabren con todas las instancias enlazadas a su maestro; y que
el ejemplo se reabre con `BASFLO_U.vssx` acoplado.

Límites:

- Los maestros de conector de una sola raíz, incluidos los conectores agrupados, se pueden soltar desde el
  Document Stencil o desde una plantilla abierta. Las capturas de Visio 16 de maestros rectos, angulares, curvos,
  de codo y agrupados están en `src/core/visio/__fixtures__/native-connector-copy-drop.json`. Los maestros de imagen y
  los maestros girados de varias raíces todavía tienen rechazos al soltarse.
- Una instancia soltada no se coloca en las capas del maestro y no recibe nombre
  (Visio la llama `Process.5`), y la página no crece para contenerla.

- Las plantillas integradas usan ShapeSheets originales con geometría relativa al tamaño,
  cuatro puntos de conexión en el contorno, una fila de tipo Shape Data y protección explícita.
  Square y Circle conservan su relación de aspecto. Una plantilla acoplada sin equivalente integrado
  se lista por nombre de archivo como no disponible.
- Los maestros del Document Stencil del dibujo se pueden copiar a My Shapes. Edit
  Stencil se aplica a los archivos de plantilla independientes descritos más abajo.
- Las vistas previas usan los primeros 200 maestros y ningún tema de página.

## Open Stencil y My Shapes, 2026-10-15 {#open-stencil-and-my-shapes-2026-10-15}

More Shapes > Open Stencil... abre plantillas `.vssx` y `.vssm` (y archivos
`.vstx`, `.vstm`, `.vsdx` y `.vsdm`, leídos por sus maestros) desde un selector de archivos. Cada una se abre como una sección del
panel Shapes con los iconos de los maestros dibujados a partir de las formas de los maestros. Soltar
o activar un maestro lo copia, con sus hojas de estilo (reutilizadas por nombre, si no,
copiadas), a la parte de maestros del dibujo la primera vez (se vuelve a encontrar por
UniqueID) y guarda una instancia que lo referencia, de modo que sus puntos de conexión
y Shape Data vienen a través del maestro. Un paso de deshacer; el dibujo guardado
se reabre con la instancia resuelta a su maestro. Clic derecho en un maestro >
Add to My Shapes lo reúne en una sección My Shapes durante la sesión.

- Las plantillas abiertas y My Shapes duran solo la sesión (los bytes quedan en
  memoria); no se recuerdan entre visitas.
- Los archivos `.vss` y `.vst` heredados y los dañados se rechazan. El VBA de un `.vssm`
  permanece en una copia guardada y el visor nunca lo ejecuta.
- Un maestro que posee imágenes u otras partes se rechaza al soltarse; los maestros de línea
  y de conector de un archivo de plantilla se listan desactivados (use la herramienta
  Connector); también se aplican los rechazos existentes del Document Stencil (grupos girados,
  imágenes).
- Las cadenas del panel Shapes siguen el `locale` del visor (en, de, es, fr, zh-CN).

## Stencil authoring {#stencil-authoring}

More Shapes > New Stencil crea una plantilla editable. El menú de acciones de la sección de la plantilla
ofrece Edit Stencil y Save Stencil. Add Selected Shape copia
una forma 2D independiente admitida, o el maestro original cuando la selección es
una instancia. El menú contextual de un maestro, accesible también con Shift+F10, ofrece
Rename Master, Delete Master y una edición de texto sin formato por defecto. Add to My Shapes
copia un maestro integrado, abierto o del documento a una plantilla de sesión que
también se puede editar y descargar.

El escritor usa las partes publicadas [Masters] y [Master Contents] con la
configuración de documento de la plantilla. Los maestros nuevos reciben un icono de 32 píxeles, y los iconos
existentes se conservan. Visio 16.0 abrió la plantilla Rectangle generada mediante
`Documents.OpenEx` en modo de solo lectura. COM devolvió un maestro, Width 1 pulg.,
cuatro filas de puntos de conexión, cero Connects internos y una fila de Shape Data
(`src/core/scripts/visio-stencil-acceptance.ps1`). Las pruebas de ida y vuelta del paquete
cubren añadir, renombrar, editar y eliminar maestros, conservar bytes VBA opacos,
y rechazar entradas de plantilla no válidas o demasiado grandes.

El editor de maestros cambia el texto sin formato por defecto. La edición de texto enriquecido y la edición visual de ShapeSheet,
los comportamientos nativos completos de los maestros y la persistencia automática de My Shapes
siguen abiertos. Algunas curvas usan polilíneas. Una instancia copiada aporta su
maestro original, sin las sustituciones de la instancia. Los maestros con dependencias de
otros maestros requieren su plantilla original.

[Masters]: https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/ac2cee21-ca0e-459b-85e3-35908a476f70
[Master Contents]: https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/10b28d2f-d32d-4b8c-96f5-dad13d32dd11

## Funciones de ShapeSheet evaluadas al editar, 2026-10-15 {#shapesheet-functions-evaluated-on-edit-2026-10-15}

Un cambio de tamaño o un movimiento ahora recalcula las celdas cuyas fórmulas usan `ROUND` (los dígitos como
decimales, redondeo del punto medio alejándose de cero), `INT` (suelo), `TRUNC`, `POW`, `EXP`,
`LN`, `LOG10`, `ASIN`, `ACOS`, `ATAN`, y las constantes `TRUE` y `FALSE`,
además de la aritmética, `IF`, `AND`/`OR`/`NOT`, `MIN`/`MAX`, `ABS`,
`SQRT`, la trigonometría, `BOUND`, `MODULUS`, `CEILING` y `FLOOR` que ya manejaba
antes. Antes de esto, toda celda afectada que usara una de ellas rechazaba la edición
(`EDIT_UNSUPPORTED_FORMULA`). Las unidades siguen al argumento (una longitud redondeada sigue
siendo una longitud; `ASIN`/`ACOS`/`ATAN` devuelven ángulos). Actualización 2026-10-30: el recálculo ya no
rechaza lo que no puede seguir. Un `INDIRECT` calculado y `EVALCELL` se resuelven durante la evaluación
(con protección contra ciclos), `DEPENDSON` nombra sus dependencias, una función que no puede ejecutar (`SETATREF`, funciones de campo y
de propiedades del documento, `FONT`, funciones desconocidas) conserva su valor en caché y se informa como el
diagnóstico `FORMULA_STALE` (Visio la recalcularía, así que puede estar desactualizada hasta que lo haga), y las celdas
de formas agrupadas, con instancia o conectadas se leen como entradas cuando la edición no las alcanza. Se siguen
rechazando: las fórmulas que no se analizan, los datos `Polyline`/`NURBS`, una edición que a su vez alcanza una celda agrupada o
heredada, las celdas que solo define un maestro, y las protecciones de admisión estáticas para las ediciones de una celda dinámica. El significado de los dígitos de `ROUND` proviene de la
documentación de la función y todavía no se ha comprobado frente a Visio.

### Las ediciones normales sustituyen las fórmulas como lo hace Visio, 2026-12-19

Mover una forma de página corriente, o cambiar su tamaño con un controlador o por sus dimensiones, escribe el nuevo pin o
tamaño en lugar de la fórmula que contenía la celda, también cuando esa fórmula lee otras hojas, llama a una
función que el editor no puede ejecutar o contiene un `GUARD` dentro de una expresión mayor, y recalcula las
celdas que la leen, también en otras páginas. Un `GUARD` alrededor de toda la fórmula sigue rechazando
la edición. Un valor bajo un `BOUND` que abarca toda la fórmula se mantiene dentro de sus límites y permanece en la fórmula,
y una edición de una celda `SETATREF` se escribe en la celda que esta nombra (`edit-formula-writer.ts` enumera las
formas,
`edit-replaced-formulas.test.ts` las comprueba). Visio 16 (compilación 20625) hizo lo mismo con
`Shape.SetCenter` y `Shape.Resize`, y
los valores guardados coinciden (`scripts/office/visio/record-visio-replaced-formulas.ps1`). Un eje
cuya posición no cambia conserva aquí su fórmula, como con `Selection.Move` en Visio;
`SetCenter` la descarta.

Actualización 2026-12-28: `BOUND` y `SETATREF` también reciben el valor en líneas, grupos y formas de plantilla, en
un volteo, en un extremo de línea y en celdas de formato y configuración de página. `SETATREF` lo pasa a través de una cadena de
celdas, a varias celdas, a la página y a una celda de valor de otra forma. Un cambio de tamaño con controlador permite que un
pin limitado se detenga en su límite. Cuando un límite fija el tamaño, un controlador lateral mantiene el lado opuesto en su
sitio y uno de esquina no: el pin va donde lo situaría el tamaño completo, como en Visio
(grabado en las ocho direcciones, `edit-limits-native.test.ts`). Comprobado frente a otras 63 operaciones grabadas en Visio 16
(`scripts/office/visio/record-visio-redirected-values.ps1`, `edit-redirected-values.test.ts`). Se siguen
rechazando: un destino protegido, la posición o el formato de otra forma como destino, cualquiera de las dos funciones en
un pin local o en el formato de una forma de plantilla, y un movimiento de línea que un límite acortaría.

## Los conectores en ángulo recto rodean las formas colocables, 2026-10-10 {#right-angle-connectors-route-around-placeable-shapes-2026-10-10}

Los conectores en ángulo recto dibujados aquí ahora evitan otras formas como lo hacen los de Visio.
Registrado a partir de Visio 16 (`scripts/office/visio/record-visio-connector-route.ps1`):

- Visio traza un conector dinámico alrededor de formas colocables únicamente (`ObjType` 1).
  Una forma con `ObjType` 0 sigue estorbando en el camino de un conector, y Visio establece
  `ObjType` en 1 en ambas formas cuando se pega a ellas un conector dinámico.
- Su desvío gira 3/16 de pulgada antes de la forma y pasa a 3/16 de pulgada por encima de ella.

Implementado para coincidir: al pegar un conector se marcan sus destinos como colocables (un
`ObjType` que ya está definido, o calculado por una fórmula, se deja como está); cuando se
dibuja un conector en ángulo recto, se vuelve a pegar o se vuelve a disponer porque una forma
pegada se movió o cambió de tamaño, la ruta rodea las demás formas colocables locales de la página
con la misma holgura de 3/16 de pulgada, y la vista previa del arrastre
muestra la misma ruta. Para la escena registrada (dos formas con una forma colocable de tres pulgadas de alto
entre ellas), el primer giro y la altura del desvío son iguales a
los de Visio. Un archivo guardado así se abre en Visio sin reparación, con la ruta
y ambos registros de pegado intactos.

La búsqueda es el enrutador de conectores ortogonales de PowerPoint, trasladado a
`ooxml-core/geometry` y compartido por ambos productos.

No es el enrutador de Visio, y sigue habiendo diferencias:

- Visio elige los lados pegados junto con la ruta; aquí los lados son el
  par más cercano, elegido primero. En la escena registrada Visio termina en la parte superior de
  la segunda forma y esta ruta termina en su lado izquierdo.
- Solo se enruta un conector que se está disponiendo. Soltar o mover una forma
  no relacionada sobre un conector existente no lo vuelve a enrutar (Visio sí lo hace).
- Las instancias de patrón no son obstáculos, porque su tamaño y `ObjType` pueden residir
  en el patrón. Se consideran como máximo los 24 obstáculos más cercanos.
- Sin espaciado entre conectores paralelos, sin Re-Layout. (Los saltos de línea se dibujan
  ahora; véase la sección anterior sobre ellos.)
- El propio conector Dinámico de Visio (una instancia de patrón) todavía no se puede volver a enrutar ni
  volver a pegar aquí. La instancia registrada conserva `PinX`, `PinY`, `LocPinX`,
  `LocPinY`, `TxtPinX`, `TxtPinY` y el control TextPosition como fórmulas
  heredadas con cachés locales, `Width` y `Height` como fórmulas `GUARD` cuya
  forma cambia con la ruta (`GUARD(0.25 in)` para un tramo recto), y su
  Geometry como invalidaciones parciales de las filas del patrón. Escribir esa forma requiere
  las filas del patrón, la regla de posición del texto y más casos registrados; no está
  hecho, y esos conectores se rechazan con un mensaje en lugar de reescribirse.

- Sin saltos de línea, sin espaciado entre conectores paralelos, sin Re-Layout.
- El propio conector Dinámico de Visio ahora se vuelve a disponer (véase la sección anterior).

## Formas de plantilla: mover, redimensionar, girar y dar formato, 2026-10-10 {#stencil-shapes-move-resize-rotate-and-format-2026-10-10}

Las formas soltadas desde una plantilla (instancias de patrón) formadas por una sola forma simple ahora
admiten los controladores de tamaño, Size & Position, Rotate y Flip, el controlador de giro,
el arrastre y el desplazamiento por pasos, y el formato de relleno, línea y texto (cinta, Format Shape,
cuadro de diálogo Text, Format Painter, Rotate Text). Antes, solo podía cambiar su texto.

- Guardado como lo guarda Visio, registrado a partir de Visio 16: la celda de tamaño, anclaje, ángulo
  o formato modificada se convierte en un valor local de la forma, y cada celda heredada
  que se deriva de un nuevo tamaño o posición (anclaje, bloque de texto, geometría,
  puntos de conexión) recibe un valor actualizado que conserva la fórmula del patrón. Para
  las formas de diagrama de flujo Process, Decision, Document y Data de Visio, las celdas dibujadas
  escritas son iguales a las de Visio; los archivos escritos así se reabrieron en Visio 16, que
  mostró el nuevo tamaño, posición, ángulo y formato con las fórmulas del patrón
  aún en su lugar.
- Las formas de plantilla están en la capa de su plantilla. Eso ya no las bloquea; una
  capa bloqueada sí lo sigue haciendo. Las formas dibujadas asignadas a una capa siguen como antes.
- Las formas dibujadas en un dibujo que también contiene formas de plantilla se pueden mover y
  formatear de nuevo: las comprobaciones que protegen los valores guardados ya no se detienen en las
  fórmulas de menú, complemento y contenedor que lleva toda forma de plantilla de Visio.

No hecho, cada caso se rechaza con un mensaje en lugar de dar un resultado erróneo:

- Una forma de plantilla con un conector de plantilla pegado que no está construido como el
  conector Dinámico de Visio no se puede mover, redimensionar ni girar. El conector
  Dinámico en sí ahora sí la sigue (véase la sección anterior).
- Formas de plantilla compuestas por varias formas (grupos), líneas y conectores de plantilla,
  y formas dentro de una instancia de grupo.
- Una fórmula de patrón que no sea aritmética simple sobre las celdas propias de la forma, cuando
  una celda dibujada depende de ella.
- Una forma de plantilla cuyo patrón la dimensiona a partir de su texto sigue al texto solo
  donde el texto se puede medir (véase la sección sobre formas que se dimensionan
  a partir de su texto); de lo contrario conserva su tamaño guardado.

## Pestañas de la cinta comprobadas con Visio, pestañas de complementos, 2026-10-10 {#ribbon-tabs-checked-against-visio-add-in-tabs-2026-10-10}

Los grupos y comandos de cada pestaña se leyeron de Visio 16 mediante UI
Automation y se compararon con esta cinta. Cambiado para coincidir:

- Home > Paragraph tiene Rotate Text. Según lo registrado en Visio, cada uso suma 90
  grados a `TxtAngle` y deja intactos el tamaño y el anclaje del bloque de texto; requiere
  una forma bidimensional de nivel superior.
- Insert > Pages es New Page (antes era Blank Page); Online Pictures se eliminó,
  porque Visio no tiene ese botón.
- Data tiene los cinco grupos de Visio: External Data, Data Graphics (con Position,
  Configure y Auto Space), Display Data, Show/Hide (con Data Graphic Fields)
  y Advanced Data Linking.
- Process tiene SharePoint Workflow; Review tiene Accessibility e Ink; View >
  Show tiene el iniciador Ruler & Grid y el orden de casillas de verificación de Visio.
- La barra de título centra el nombre del dibujo y mantiene la cuenta a la derecha.

Los comandos añadidos solo para coincidir están deshabilitados e indican el motivo en su información sobre herramientas:
Position, Configure, Auto Space, Data Graphic Fields, Link Data, Advanced Data
Graphics, los cuatro comandos de SharePoint Workflow, Check Accessibility, Ink y
el iniciador Ruler & Grid.

Sigue siendo distinto de Visio:

- Los iconos son los iconos de línea monocromos compartidos, no los de color de Visio.
- View > Views conserva Full Screen, que Visio no tiene.
- Una cinta estrecha se desplaza; Visio contrae los grupos en botones.
- La ventana Shapes abre la plantilla Basic Shapes para todos los dibujos; Visio
  abre las plantillas guardadas con el dibujo (Basic Flowchart Shapes para un
  diagrama de flujo).

Un anfitrión puede añadir sus propias pestañas después de Help (`ribbonAddIns`, véase la página de la API), como
hace un complemento en Visio. El visor no incluye ninguna pestaña de complemento.

## Comentarios, Shape Reports, Check Diagram y Subprocess, 2026-10-09 {#comments-shape-reports-check-diagram-and-subprocess-2026-10-09}

Los comentarios de revisión se leen de `visio/comments.xml` (los `AuthorList` y `CommentList`
de Visio 2013 y posteriores, relacionados desde la parte del documento) en el modelo,
junto con las filas de sección `Annotation` de Visio 2010, que se muestran en solo lectura.
Review > New Comment, Comments Pane, Add
Comment de los menús contextuales de forma y de página, y File > Info > Add Comment abren el panel de comentarios compartido de ooxml-ui.
Los comentarios de Visio son planos, de modo que los comentarios de una forma (o de la página) se leen como
una sola conversación: una respuesta añade otro comentario en la misma forma, Resolve establece
el indicador `Done` de Visio en todos ellos, y Edit (comentarios propios, por el nombre del
perfil compartido) y Delete modifican entradas individuales. El autor es el nombre del perfil de File >
Account (o "Anonymous"). El núcleo crea la parte de comentarios, su
relación y la invalidación del tipo de contenido cuando el dibujo no tiene ninguna; se conservan como máximo
10 000 comentarios de hasta 16 384 caracteres. Las formas comentadas y
la página muestran en el lienzo un marcador con el recuento que abre la conversación. No
se admiten: los comentarios en hilo de Visio para la web, las @menciones, el
posicionamiento de comentarios en la página y la reapertura nativa en Visio de los comentarios escritos por el núcleo (aún
no verificada en Visio).

Review > Shape Reports muestra las formas de la página actual o de cada
página de primer plano (página, ID, nombre, tipo, ID de patrón, tamaño, anclaje, texto y valores visibles de
Shape Data; los miembros de un grupo después de su grupo) con Export CSV (una descarga
local, con el texto con aspecto de fórmula neutralizado) y Copy (texto separado por tabuladores). Las
definiciones de informe de Visio (`.vrd`), la salida a Excel/XML, los filtros y las agrupaciones no están
admitidos.

Process > Check Diagram ejecuta las reglas genéricas propias de este visor: conectores pegados
por un solo extremo, formas con nombre de conector pegadas por ninguno de los extremos, conectores
pegados a la misma forma por ambos extremos, formas totalmente fuera de la página, formas
apiladas exactamente sobre otra forma, y formas sin texto que no dibujan nada,
agrupadas en los conjuntos de reglas Connectivity, Placement y Content que Rules to Check
activa y desactiva. La ventana Issues las lista; al elegir una se selecciona la forma.
Los conjuntos de reglas propios del dibujo (`visio/validation.xml`) se ejecutan después: se evalúan
RuleFilter y RuleTest, y una regla que no se puede calcular aparece como no comprobada, nunca como
superada. En un dibujo editable, los problemas encontrados y lo que se omite con Ignore This Issue o
Ignore Rule se guardan como los guarda Visio. Al eliminar una forma o una página, ya sea con cualquier
comando o desde otro colaborador, se retiran a la vez los problemas guardados de ella, y deshacer
los devuelve; una forma nueva que reciba el ID liberado empieza sin ellos (`visio/edit-validation-prune.test.ts`,
`visio/collab/issue-targets.test.ts`). En una sala compartida, deshacer no siempre los devuelve: si una
persona elimina una forma con problemas, otra elimina después una forma distinta con problemas y la
primera deshace, la forma vuelve sin su problema ni su marca Ignored. Al combinar dos copias guardadas
que eliminaron cada una una forma distinta con problemas se produce un conflicto; no se combinan sus
problemas. Import Rules From copia los conjuntos de reglas de otro
dibujo. El conjunto Flowchart integrado en Visio no se ofrece, y las reglas BPMN, que comprueba código
de Visio, aparecen como no comprobadas. Leer las expresiones y evaluarlas en cada forma comparten un
único límite de trabajo. Si la propia comprobación falla, todas las reglas aparecen como no
comprobadas, con el motivo.

Process > Create New inserta una página después de la página actual y vincula la
forma seleccionada a ella con un hipervínculo de página; Create from Selection mueve las
formas de nivel superior seleccionadas a una página nueva (mismas posiciones) y las sustituye por
un rectángulo rotulado y vinculado con el nombre de la página; Link to Existing vincula la
forma seleccionada a otra página. Cada uno es una transacción y un paso de deshacer.
Create from Selection admite solo las formas que admite el portapapeles de formas (sin pegar,
sin capa, hojas locales sin referencias externas) y rechaza las formas con campos de texto
o fórmulas que leen el número, el recuento o el nombre de página. El patrón de forma de subproceso
de Visio y su sincronización automática del nombre de página no se reproducen.

## Diseño, capas, selección, guías y salida, 2026-10-09 {#layout-layers-selection-guides-and-output-2026-10-09}

- **Design > Re-Layout Page** (galería: Flowchart top to bottom, Flowchart left to
  right, Hierarchy, Compact Tree, Circular) y el iniciador del grupo **Layout**
  (estilo, espaciado, página actual o selección). El grafo de conectores proviene de las filas Connect
  de la página (de inicio a fin del conector); la disposición es una pequeña colocación por capas
  (al estilo Sugiyama: ruptura de ciclos, capas por camino más largo o por anchura,
  ordenación por baricentro), un árbol con sangría o un círculo por componente conexo, con
  las formas no conectadas en una cuadrícula a continuación (`geometry/graph-layout.ts` compartido). Se
  aplica como un lote de ediciones `move-shape` (un paso de deshacer); los conectores con el
  pegado dinámico propio del visor siguen mediante el recálculo de pegado del núcleo. No es el motor de
  disposición de Visio: sin estilos de enrutado de conectores, sin cambio de tamaño de página, sin
  reconocimiento de contenedores ni calles; el pegado guardado por Visio, los patrones y las formas bloqueadas y protegidas
  se dejan en su lugar (contadas en el mensaje de estado) o los rechaza la admisión del núcleo.
- **Home > Arrange > Position > Auto Align & Space** agrupa los centros de las formas en
  filas y columnas, ajusta cada grupo a una línea central común y espacia las filas y
  columnas de manera uniforme (al menos 0.25 in). No sigue el flujo de los conectores como lo hace
  el comando de Visio.
- **Home > Editing > Layers > Assign to Layer...** escribe `LayerMember` en
  las formas de nivel superior y puede añadir capas nuevas a la sección Layer de la página en la misma
  transacción (`assign-layers`). Las pertenencias mixtas se mantienen por forma. Se rechazan los grupos, las capas
  bloqueadas, la pertenencia dirigida por fórmula y las fórmulas que leen `LayerMember`.
  Las formas en capas desbloqueadas se pueden mover, agrupar y desagrupar; el formato, el cambio de tamaño,
  la duplicación y la ordenación de formas en capas dibujadas aquí siguen rechazándose.
- **Home > Editing > Select > Select by Type...** selecciona por tipo de forma (formas,
  grupos, conectores y líneas, formas de solo texto, imágenes y objetos), por capa
  o por ID de patrón (los nombres de patrón no se modelan; el nombre de una instancia rotula cada una).
- **Home > Paste Special...**: formas de Visio (el portapapeles de formas propio del visor),
  texto sin formato (un cuadro de texto nuevo) e imagen (PNG, JPEG o GIF mediante la
  edición de inserción de imágenes). Necesita el permiso de lectura del portapapeles del navegador;
  Picture necesita `navigator.clipboard.read`. Ningún otro formato.
- **View > Guides**: las guías de página (formas `Type="Guide"`) se dibujan cuando se muestran;
  arrastre desde la regla superior o izquierda para añadir una, arrastre una para moverla, haga clic y
  pulse Suprimir para quitarla (`create-guide`, `move-guide`, `delete-guide`). Al mover
  formas se ajustan a las guías mostradas. Se rechazan las guías a las que están pegadas formas;
  las formas no se pegan a guías; las guías no se imprimen ni se exportan.
- **View > Dynamic Grid** ajusta las formas en movimiento a los bordes y centros de otras formas
  con indicaciones de alineación. No son las indicaciones de espaciado de Visio ni el ajuste relativo a la cuadrícula.
- **View > Task Panes > Drawing Explorer**: un árbol en un cuadro de diálogo con páginas, capas, formas
  (con miembros de grupo) y patrones usados; al activar un elemento se navega o se selecciona.
  No es un panel acoplable y no lista estilos, fuentes ni datos externos.
- **File > Export > Create PDF/XPS Document**: una página de imagen por página de primer plano
  al tamaño de página del dibujo (JPEG a 150 ppp, limitado a 4096 px), escrita por
  el escritor de páginas PDF compartido de `ooxml-ui`. El texto no se puede seleccionar y nada es
  vectorial; no se ofrece XPS. **Change File Type** ofrece solo VSDX, SVG, PDF y PNG.
- **Help** (F1) y **Show Training** abren la guía del visor
  (christophervr.github.io/ooxml/visio/) en una pestaña nueva con `noopener`; no hay
  contenido de ayuda ni de formación incluido.
- New Window, Arrange All, Cascade y Switch Windows siguen deshabilitados: el visor
  muestra una sola ventana de dibujo.

## Modo Presentación, 2026-10-09 {#presentation-mode-2026-10-09}

El modo Presentación (F5, el comando de la pestaña View y el botón de la barra de estado) muestra la
página de primer plano actual ajustada a la pantalla sobre un fondo oscuro, en solo lectura, con
las páginas de fondo compuestas debajo como en la ventana de dibujo y con la visibilidad de capas
del visor aplicada. Derecha, Abajo, Re Pág, Espacio, Intro y un clic
avanzan; Izquierda, Arriba, Av Pág y Retroceso retroceden; Inicio y Fin saltan a los extremos;
escribir un número de página y pulsar Intro salta a esa página de primer plano; Escape sale. Un
pequeño indicador de página con botones de anterior, siguiente y salir está en una esquina. La
presentación dibuja su propia copia de cada página, de modo que la página, el zoom y la
selección de la ventana de dibujo no cambian al salir. Usa la API Fullscreen cuando el navegador
lo permite y, si no, cubre el propio elemento del visor (en la suite de Office
eso es el área del editor, no toda la ventana). Full Screen se movió de F5 y
sigue en la pestaña View. No se admiten: los gestos táctiles de deslizamiento de Visio, la navegación
por hipervínculos y las sugerencias de datos de forma durante la presentación, un puntero
de lápiz o láser, y presentar en un segundo monitor.

## Temas, variantes y más efectos de forma, 2026-10-09 {#themes-variants-and-more-shape-effects-2026-10-09}

Design > Themes es un `office-ui-gallery` compartido con No Theme y seis temas
integrados definidos como datos en el núcleo (`theme-builtins.ts`): Office, cuyos acentos son
los colores de reserva de Office que Quick Styles ya usaba, y cinco temas originales
de este proyecto. No son el conjunto de temas de Microsoft. Aplicar uno envía una
edición `set-page-theme` (su propia transacción): el núcleo escribe el tema como una parte DrawingML
`a:theme` mediante el escritor `drawingml` compartido, con las extensiones de tema de Visio 2012
(ID de esquema, color de fondo, cuatro esquemas de color de variante, esquema de formato
de conector, estilos de fuente, esquemas de estilo de variante), añade su relación
con el documento y el tipo de contenido la primera vez, y establece ThemeIndex,
ColorSchemeIndex, EffectSchemeIndex, ConnectorSchemeIndex, FontSchemeIndex,
VariationColorIndex y VariationStyleIndex de la página. Los ID de esquema (1000-1005) y
los URI de extensión son propios de este proyecto; Microsoft Visio no ha vuelto a abrir estas
partes, de modo que no está verificado si las reconoce. Las formas cuya pintura es
`THEMEVAL()` cambian de color mediante los selectores de página cuando el dibujo se lee de nuevo;
las formas locales con estilo rápido aplicado mientras el dibujo no tenía tema (incluidos los
patrones de Basic Shapes soltados) llevan los colores `RGB()` de reserva exactos, y estos se
convierten en `THEMEVAL()` para que sigan al tema. Los patrones soltados ahora usan
el color de variante 1 (color de Quick Style 100), de modo que Design > Variants los vuelve a colorear.
Las formas con otros colores, las instancias de patrón y las formas con LockFormat o LockThemeColors
se dejan como están. No Theme establece esas celdas de página en 0 y devuelve esas formas
a sus colores de reserva (o, cuando el documento tiene una raíz No Style verificada,
deja que se apliquen los formatos raíz de Visio); la parte del tema permanece en el
paquete. Design > Variants muestra las cuatro variantes del tema de la página y cambia
VariationColorIndex y VariationStyleIndex. Variants > More lista Colors, Fonts,
Effects, Connectors y Embellishment deshabilitados con sus motivos: las fuentes del tema se
escriben pero el texto no las sigue, los estilos de efecto del tema no se dibujan y los
conjuntos de colores personalizados no se escriben. Los temas se aplican solo a la página actual.

Home > Effects > Glow (No Glow, 5/8/11/18 pt en los Accent 1-6 del tema de la página con
60% de transparencia, Glow Options), Soft Edges (ninguno, de 1 a 50 pt) y Reflection
(ajustada, media y completa, pegada o con desplazamiento de 4 u 8 pt) escriben GlowColor,
GlowColorTrans, GlowSize, SoftEdgesSize, ReflectionTrans, ReflectionSize,
ReflectionDist y ReflectionBlur mediante la edición `format-shape`, con la misma
admisión que las sombras. El analizador los modela y el renderizador SVG los dibuja
con filtros: el resplandor como una copia ensanchada y difuminada en el color del resplandor bajo la
forma, los bordes suaves como la geometría enmascarada por su alfa erosionado y difuminado, y la
reflexión como todo lo que dibuja la forma, reflejado bajo sus contornos y atenuado por una
máscara de degradado. Bevel y 3-D Rotation siguen deshabilitados: necesitan un renderizador 3D.

Desde 2026-12-27 el resplandor de un grupo rodea una sola vez todo lo que dibujan sus
miembros, y los reflejos incluyen texto, puntas de flecha y miembros y siempre caen
hacia la parte inferior de la página. Ambos se compararon con exportaciones PNG de Visio 16
(`record-visio-group-effects.ps1`, `group-effects-native.md`). Un grupo con una
sombra de geometría propia proyecta la sombra de todo lo que dibuja una vez que tiene una de ellas.
La sombra de un grupo contiene los reflejos de sus miembros, los bordes suaves suavizan también la
sombra, y el resplandor de un grupo girado en 3D gira con él, ensanchado 0.37
de su tamaño y no 0.45.

El resplandor de un grupo se dibuja como una sola silueta de sus miembros con líneas más anchas,
cuyo tiempo no crece con el tamaño del resplandor, y un desenfoque. El texto y las
imágenes que contiene, y la totalidad de un reflejo, repiten el dibujo por referencia. Lo que
pueden costar los resplandores, reflejos y sombras suaves de una página está limitado por el área que
pintan, ponderada por su desenfoque: 20.000 pulgadas cuadradas y 20.000 nodos repetidos
(`effect-budget.ts`). Los resplandores y reflejos que lo usan todo se pintan en cerca de un
segundo en Chromium sin tarjeta gráfica, y en unos dos al 400%. Las sombras de bordes
suaves son más lentas: una página llena de sombras grandes tarda de dos a tres segundos. Los bordes suaves de
las propias formas no están limitados, de modo que ochenta de ellas de ocho pulgadas de lado tardan unos doce
segundos. Lo que no cabe se omite, o se dibuja nítido en el caso de la sombra de bordes suaves, con un
aviso, y las sombras suaves usan como máximo la mitad: veinte resplandores de 180 pt alrededor de grupos de nueve
pulgadas no caben, trescientos grupos pequeños con resplandor, sombra y reflejo sí.
El filtro de un grupo cuenta en fracciones de pulgada (`applyFilter` en `render-effects.ts`),
porque WebKit redondea hacia abajo a unidades enteras lo que ese filtro toma.

Desde 2026-12-27 el resplandor y los bordes suaves están ajustados a exportaciones PNG de Visio 16 a 300
y 600 píxeles por pulgada (`record-visio-glow.ps1`). El resplandor es el contorno de la forma y de sus
puntas de flecha, ensanchado 0.45 de GlowSize con esquinas redondeadas y difuminado con una desviación de
un sexto de ese valor; GlowColorTrans lo escala de manera uniforme. Los bordes suaves encogen la forma
0.86 de SoftEdgesSize y difuminan con una desviación de un tercio de ese valor, sobre todos los contornos
de la forma juntos. Ninguno depende de la resolución de exportación ni de la escala del dibujo. Visio
redondea a píxeles enteros, por lo que los tamaños de pocos puntos difieren de él hasta en un píxel.

Los comandos Options del menú Effects abren el cuadro de diálogo Format Shape (`office-ui-dialog`
compartido) con las secciones Fill (color, transparencia), Line (color, grosor, tipo de
guion, transparencia) y Effects (preajuste de sombra, resplandor, bordes suaves, reflexión);
solo se envían los campos modificados, como una edición `format-shape` deshacible por cada
forma seleccionada. Las puntas de flecha, los degradados, el bisel y el giro 3D no están en él.
(Desde 2026-10-10 el iniciador de Shape Styles abre el panel de tareas Format Shape.)

Evidencia: pruebas del núcleo (parte del tema escrita y leída de vuelta por los lectores de Visio y
compartidos, relación y tipo de contenido una sola vez, selectores de página, recoloreado y
variantes mediante `parseVsdx`, No Theme, rechazos; celdas de efecto, ida y vuelta,
validación de escena, rechazos) y pruebas de UI (galerías Themes y Variants,
preajustes de efecto con estado marcado y salida SVG, cuadro de diálogo Format Shape, deshacer).

## Quick Styles y sombras exteriores, 2026-10-09 {#quick-styles-and-outer-shadows-2026-10-09}

Home > Shape Styles > Quick Styles es el `office-ui-gallery` compartido con la
cuadrícula de estilos de tema de Visio: siete colores (Dark 1 y Accents 1-6) por seis matrices de estilo
(de Subtle a Intense). Al elegir uno se envía una edición `format-shape` con `quickStyle`; el núcleo
escribe las celdas de color QuickStyle Fill/Line/Font/Shadow, las matrices Fill/Line/Effects/Font
y QuickStyleVariation 0, y restablece el patrón y la transparencia de relleno y línea
y todos los colores de carácter para que se vea el estilo, como hace Visio cuando
aplica un estilo. Cuando el contexto de tema de la forma se resuelve (el propio
resolvedor del analizador, ejecutado antes de escribir), los colores de relleno, línea y carácter se convierten en
`THEMEVAL()` con una caché `Themed` y se dibujan a partir del tema del documento. Sin
tema (dibujos nuevos, por ejemplo) reciben colores fijos a partir de una aproximación de
los estilos del tema Office (`visioFallbackQuickStyle`), escritos como `RGB()`; estos no
son los colores que Visio elegiría por sí mismo para un dibujo sin tema. Las miniaturas de la galería
siempre muestran una vista previa de los colores de reserva. Ninguna miniatura indica qué estilo está aplicado.

Effects > Shadow ofrece No Shadow y nueve preajustes de sombra exterior desplazada. El núcleo escribe
ShdwPattern, ShdwForegnd (negro), ShdwForegndTrans 60%, ShapeShdwType 1,
ShapeShdwOffsetX/Y (3 pt) y ShapeShdwBlur (4 pt, 8 pt para Center) en la forma.
El analizador modela una sombra guardada (color, opacidad, desplazamiento de página, desenfoque, escala, inclinación, interior)
y el renderizador SVG la dibuja como una copia difuminada transformada por el giro y los
volteos de la forma. Desde 2026-12-28 las sombras escaladas, oblicuas e interiores, las sombras de texto sin relleno,
de imágenes y de puntas de flecha, la anchura de un desenfoque y lo que proyecta un grupo siguen a Visio 16, en la página, en SVG y en
PDF (`shadow-kinds-native.test.ts`). Desde 2026-12-27 cada celda de sombra de tema se lee del tema
por separado, se respeta `ShapeShdwShow` en los grupos y sus miembros, y un relleno transparente o
translúcido no proyecta más sombra de la que cubre (`fills-shadows-native.test.ts`, grabado desde
Visio 16). Las demás celdas de tema de relleno, línea, texto y efectos también se leen una por una
(`theme-paint-native.test.ts`). Bevel y 3-D Rotation siguen deshabilitados
con sus motivos (Glow, Soft Edges y Reflection: véase arriba).

Ambas ediciones usan la admisión existente: solo formas locales, sin capa, sin agrupar y que no
son de patrón, LockFormat y las celdas protegidas rechazan de forma atómica, y una caché
de fórmula de tema numérica que quedaría obsoleta se rechaza con
`EDIT_UNSUPPORTED_FORMAT_DEPENDENCY` (las cachés `Themed` están exentas porque los lectores
las resuelven a partir de los selectores actuales). Deshacer/rehacer usa el historial de origen.
Evidencia: pruebas del núcleo (celdas escritas, ida y vuelta de parseVsdx, colores resueltos por tema y
de reserva, modelo de sombra y validación de escena, rechazos), pruebas de UI
(enrutamiento de galería y sombra, habilitación, preajuste marcado, sombra SVG) y una
ejecución de la suite de producción en Chromium con estilo en tres Basic Shapes soltadas. La reapertura
nativa en Visio y la comparación de píxeles de estilos y sombras no se han hecho.

## Insertar imágenes, vínculos y ScreenTips, 2026-10-09 {#insert-pictures-links-and-screentips-2026-10-09}

Insert > Pictures y las imágenes soltadas en el lienzo incrustan PNG, JPEG, GIF, BMP,
TIFF, SVG estático y EMF clásico acotado validados como formas `Type="Foreign"`. Cada una
tiene celdas `ImgWidth`/`ImgHeight`, una parte `visio/media` y una relación de imagen
interna. Las imágenes se centran en su tamaño natural a 96 DPI, un EMF al
tamaño de su marco en milímetros, y se reducen
para ajustarse al 80% de la página. La selección, el movimiento, el cambio de tamaño y la eliminación usan las
ediciones existentes. La eliminación deja el medio y la relación en el paquete.

Los límites de imagen son 8 MiB, 16 megapíxeles y 16384 píxeles por lado, con límites más
estrictos para SVG y EMF. BMP admite líneas de exploración sin comprimir y con campos de bits.
TIFF admite una sola imagen en tiras con muestras admitidas y datos sin comprimir,
LZW o PackBits. El visor decodifica TIFF a PNG para mostrarlo y conserva
el medio TIFF al guardar. SVG acepta ilustraciones estáticas UTF-8 y referencias internas de degradado.
Rechaza scripts, hojas de estilo, referencias externas y elementos no
admitidos. El PNG animado sigue sin admitirse.

Una prueba de automatización de Visio 16.0 importó un SVG simple como formas agrupadas. Los archivos VSDX
creados aquí se reabrieron y se dibujaron en esa compilación de Visio para las muestras BMP,
TIFF LZW y EMF clásico probadas. El medio SVG se dibujó en este visor y
apareció en blanco en Visio de escritorio. Una relación de imagen SVG a PNG también apareció
en blanco en Visio de escritorio. Microsoft documenta esa relación para los dibujos web.
[MS-VSDX fallback images](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/df1d23b8-6a30-4991-bfeb-062f265ab5a1)

Insert > Link (Ctrl+K, también el menú contextual de la forma) añade, edita o quita una
fila local de la sección Hyperlink (Address, SubAddress como nombre de página, Description).
Ctrl+clic sigue el vínculo predeterminado o el primer vínculo visible: las direcciones http, https y
mailto seguras se abren en una pestaña nueva con `noopener`, y los destinos de página cambian de
página; la propia aplicación nunca navega. Insert > ScreenTip establece o borra la
celda Comment de la forma, que se muestra como información del SVG y en la ventana Shape Data.
Ambos rechazan las instancias de patrón (secciones heredadas), las celdas dirigidas por fórmula y los
dibujos cuyas fórmulas leen celdas `Comment` o `Hyperlink`. Los ScreenTips y
los campos de vínculo son de una sola línea (como máximo 4096 caracteres) porque el escritor XML
no puede conservar los saltos de línea en los atributos. Insertar > Objeto incrusta archivos
DOCX, XLSX o PPTX locales sin macros de hasta 16 MiB como iconos.
La importación de DWG/DXF sigue deshabilitada. Insert >
Chart está disponible (véase la sección siguiente).

## Insert > Chart, 2026-10-17 {#insert-chart-2026-10-17}

Insert > Chart abre el `office-ui-chart-picker` compartido (el mismo cuerpo que Insert Chart de Excel:
galería de tipos, agrupación, título, cuadrícula de datos y vista previa en vivo) e incrusta
el resultado como un objeto: un libro de Excel con los datos del gráfico más una
vista previa EMF, de modo que el gráfico se pueda editar después como datos. El lienzo dibuja el gráfico
a partir de su propio libro, así que se mantiene nítido y sigue los cambios de tamaño, y al hacer doble clic
se abre Edit Chart con su tipo, título y datos. Al guardar se vuelve a dibujar el gráfico a partir de
esos datos; el formato aplicado al libro incrustado en Excel no se conserva. La reapertura
de un gráfico exportado en Visio no consta en el registro de verificación. Evidencia:
`viewer-insert-chart.ts`, `render-embedded-chart.ts` y sus pruebas.

## Edit Data y Format Chart del objeto de gráfico, 2026-10-23 {#chart-object-edit-data-and-format-chart-2026-10-23}

El menú contextual de un objeto de gráfico añade Edit Data y Format Chart (solo se muestran para un
objeto de gráfico). Ambos leen la parte de gráfico del libro incrustado como un modelo de
gráfico neutro: Edit Data es el `office-ui-chart-data-sheet` compartido (nombres, categorías y
valores; añadir y quitar series y categorías; pegar), Format Chart el
`office-ui-chart-format-pane` compartido (relleno y contorno del área del gráfico, área de trazado,
título, leyenda, ejes, líneas de cuadrícula y series, opciones de series y ejes, opciones de leyenda y
de etiquetas de datos), con vista previa en vivo. OK escribe la parte de gráfico de vuelta mediante
las operaciones de edición de gráficos compartidas, reescribe el bloque de datos en A1 de la hoja del
gráfico cuando los datos cambiaron (las referencias de series lo siguen; las ediciones solo de formato
dejan las celdas intactas), y sustituye el libro del objeto y la vista previa EMF como una
edición deshacible. A diferencia de Edit Chart con doble clic, el formato que ya está en la parte se
conserva. Actualizado 2026-10-26: los efectos admitidos, 3D de forma, texto, rellenos de patrón, marcadores,
líneas de tendencia/barras de error y títulos de ejes ahora usan controles compartidos. La asignación de medios de imagen y
los casos combinados o de origen no admitidos siguen limitados. Un gráfico cuyos datos estaban en otro lugar de su
libro sigue teniendo esos datos sustituidos por el bloque estándar de este flujo de trabajo. Evidencia: `viewer-chart-editor.ts` y su prueba,
`core/xlsx/embedded-chart-space.ts` y su prueba, `e2e/visio/chart-object.spec.ts`.

La validación nativa del 2026-10-26 reabrió y volvió a guardar un libro de gráfico incrustado elegible en
Visio 16, conservando un título editado y la asignación de color heredada. El flujo de trabajo avanzado de Format Chart
en el navegador también verifica la persistencia de líneas de tendencia y barras de error. Estas comprobaciones no establecen
la activación OLE ni la fidelidad de píxeles de la vista previa nativa. Las partes con contenido que no se puede conservar son de solo lectura, con
un motivo localizado. Las primitivas de diagrama compartidas no añaden compatibilidad nativa con SmartArt de Visio.

## Cuadro de diálogo Text, Text Block, Symbol, Field y revisión ortográfica, 2026-10-09 {#text-dialog-text-block-symbol-field-and-proofing-2026-10-09}

Los iniciadores de los grupos Font y Paragraph de Home abren un cuadro de diálogo Text (`office-ui-dialog`
compartido) con las pestañas Font (fuente, estilo, tamaño, color, transparencia, mayúsculas y minúsculas,
superíndice/subíndice, subrayado, tachado, idioma), Character (espaciado entre
letras), Paragraph (alineación, sangrías, espaciado anterior/posterior, interlineado como
múltiplo o en puntos exactos), Text Block (alineación vertical, márgenes, color de fondo
del texto y transparencia) y Bullets (los siete estilos integrados de Visio
o un carácter personalizado). Solo se escriben los campos modificados, como una edición `format-text`
deshacible sobre todo el texto de cada forma seleccionada; mientras se edita
texto en una forma se aplican a los caracteres seleccionados, y los campos de párrafo
y las tabulaciones a los párrafos en los que está la selección o el punto de inserción
(`viewer-text-dialog-range.test.ts`). Sin texto seleccionado, Bold, Italic,
Underline, Strikethrough, fuente, tamaño y color de la cinta (y Ctrl+B, Ctrl+I
y Ctrl+U) esperan al texto que se escriba después: los botones los muestran en el punto de
inserción, moverlo los descarta, y se guardan con el texto como un solo paso de deshacer
(`viewer-inline-text.test.ts`). La pestaña Tabs escribe las tabulaciones (véase la
sección anterior sobre ellas). La escala de carácter y los desplazamientos de posición, el
subrayado/tachado doble, la línea superior y la fuente de viñeta se dibujan pero no se ofrecen. El renderizador ahora dibuja el espaciado
entre letras, las mayúsculas todas/iniciales/versalitas y el superíndice/subíndice (0.65 del tamaño,
elevado 0.477 o bajado 0.14 de él, como Visio 16 dibuja Arial y Segoe UI). Un fondo de texto
es un solo rectángulo detrás de todas las líneas.
El texto vertical (`TextDirection`) se dibuja y se edita en el sitio desde 2026-12-29, según lo registrado en Visio 16
(`vertical-text-native.md`); todavía ningún comando lo establece.

Home > Tools > Text Block (Ctrl+Shift+4) enmarca el bloque de texto de la forma seleccionada
con un cuerpo móvil, ocho controladores de tamaño y un controlador de giro (grados enteros).
Al soltar se escriben TxtPinX/TxtPinY/TxtWidth/TxtHeight como fórmulas `Width*k`/`Height*k`,
TxtLocPin como la mitad del bloque y TxtAngle, de modo que el bloque sigue los cambios de tamaño
posteriores. Se aplica solo a formas 2D locales de nivel superior (no líneas, grupos,
patrones ni formas en capas). Escape desactiva la herramienta.

Insert > Symbol abre el `office-ui-symbol-picker` compartido (símbolos comunes más
un campo de código de carácter). Con el editor de texto de la forma sosteniendo el cursor, lo inserta
en el cursor como un borrador sin aplicar; de lo contrario lo añade al texto de la
forma seleccionada con una edición de intervalo (el texto vacío se sustituye); añadir directamente
después de un campo final se rechaza, porque una edición de intervalo debe sustituir al menos
un carácter fuera de un campo. Insert > Field inserta
un `<fld>` y una fila Field para Date/Time (actual, creación, último guardado, última edición,
impresión), Document Info (título, autor, asunto, responsable, empresa, categoría,
palabras clave, descripción), Page Info (nombre, número, recuento), Geometry (Width,
Height, Angle) o una fórmula numérica personalizada sobre las celdas propias de la forma, con un
subconjunto admitido de imágenes de formato. Los campos de página, documento y fecha se evalúan
cuando se abre el dibujo; los campos de geometría siguen el recálculo por cambio de tamaño. Los campos
son atómicos en el editor de texto: las ediciones a su alrededor se guardan como ediciones de intervalo y
las ediciones que tocan un campo se rechazan con un motivo. La reapertura nativa en Visio de
estas filas Field (Type, imágenes de formato, celdas de categoría de UI ausentes) no está
verificada.

Review > Spelling (F7) selecciona la forma de texto seleccionada o la primera de la página y
abre el editor de texto de la forma con la revisión ortográfica nativa del navegador
(`spellcheck`); no se incluye ningún diccionario y no se recorren automáticamente otras formas.
Review > Language marca el texto de las formas seleccionadas con un
idioma de revisión (Char.LangID). Review > Thesaurus muestra sinónimos cuando la aplicación
anfitriona pasa `customization.proofing.thesaurus`; si no, sigue deshabilitado, porque no se incluye
ningún diccionario de sinónimos.

## Sustitución de texto enriquecido y núcleo de tamaño de página fijo, 2026-10-09 {#rich-text-replacement-and-fixed-page-size-core-2026-10-09}

Las sustituciones de intervalo de origen ahora conservan el formato de carácter admitido dentro de
los párrafos. El planificador acotado existente emite estos comandos, mientras que los saltos de
párrafo conservan el escritor de texto sin formato. Veinticuatro salidas nativas enriquecidas y 18 salidas
sin formato coinciden y se reabren en Visio 16. Los campos, la eliminación de párrafos enriquecidos, los cambios de salto
de párrafo y los límites de marcadores en conflicto siguen rechazándose de forma atómica.

El comando de tamaño de página selecciona dimensiones de dibujo fijas/personalizadas sin mover
formas ni cambiar el papel de la impresora. La evidencia de comparación nativa y reapertura abarca
28 salidas con dimensiones fijas, modos de tamaño y un documento creado por el núcleo.
Las dependencias de fórmula de tamaño de página afectadas o desconocidas se rechazan.

## Configuración de página, fondos y saltos de página, 2026-10-09 {#page-setup-backgrounds-and-page-breaks-2026-10-09}

Design > Page Setup funciona mediante ediciones de página del núcleo, cada una un paso deshacible:
Orientation intercambia la página y escribe PrintPageOrientation; Size ofrece Letter,
Tabloid, Legal, Statement, Executive, A3, A4, A5, B4, B5, ANSI C-E y ARCH C-D
en la orientación de la página, Fit to Drawing (la página se redimensiona a la extensión de las formas
de nivel superior y las formas movibles se desplazan sobre ella en una transacción; los
conectores pegados las siguen; cualquier otra forma que no se pueda mover rechaza el ajuste) y
More Page Sizes. Auto Size alterna DrawingResizeType (1 activado, 2 desactivado); mientras está
activado, una creación, movimiento, cambio de tamaño, pegado o duplicación que deja formas más allá del
borde derecho o superior hace crecer la página en mosaicos de impresión completos (el papel guardado menos sus
márgenes al zoom de impresión; si no, el tamaño de la página). Visio también hace crecer la página hacia la izquierda
y hacia abajo moviendo el origen de la página; eso no está hecho, y un crecimiento que el núcleo
no puede demostrar se omite con un diagnóstico mientras la edición de la forma se mantiene.

El cuadro de diálogo Page Setup (iniciador del grupo, y File > Print > Page Setup) edita el
papel de la impresora (PaperKind) y su orientación, el tamaño de página (personalizado, estándar,
igual que el papel de la impresora o ajustado al contenido del dibujo), la escala del dibujo (PageScale
y DrawingScale en in, ft, mm, cm o m; la página física se conserva y las formas mantienen
sus unidades de dibujo, de modo que las fórmulas dependientes como ThePage!DrawingScale se
rechazan) y las propiedades de página (nombre, tipo de primer plano/fondo con el orden
de pestañas de Visio, y el fondo BackPage). Los márgenes, el zoom de impresión, la impresora y
las listas predefinidas de escalas de arquitectura/ingeniería no se editan. La tabla
de papel solo conoce los códigos DMPAPER comunes.

Backgrounds y Borders & Titles son diseños pequeños propios de este visor (fondos Solid,
Band y Verticals; bordes Simple, Banner y Underline), no los patrones de plantilla
de Visio. Como Visio, crean una página de fondo llamada
VBackground-n, la asignan mediante BackPage y dibujan en ella rectángulos locales simples;
Background Color vuelve a colorear el fondo aplicado. El título es texto simple editable
inicializado con el nombre de la página: no es un campo PAGENAME y no sigue
los cambios de nombre posteriores. Las formas usan tamaños explícitos, de modo que no se reajustan cuando
la página se redimensiona más tarde (aplique el diseño de nuevo). Se rechaza una página que use su propia
página de fondo que no sea VBackground. No Background y No Border quitan
esas formas; la página VBackground se elimina cuando queda vacía y ninguna otra página
la usa.

View > Page Breaks dibuja líneas discontinuas donde las hojas impresas dividen la página, en mosaico
desde la esquina superior izquierda según el papel, la orientación, los márgenes y el zoom de impresión
guardados. Sin un PaperKind guardado, se supone Letter (la información sobre herramientas de la casilla lo
indica). El origen real del mosaico de Visio, el centrado y el solapamiento no se reproducen, y
nada de esto se ha reabierto todavía en Visio.

## Sustitución con ámbito y salida SVG de grosor cero, 2026-10-09 {#scoped-replacement-and-zero-weight-svg-output-2026-10-09}

Los controles compartidos de Find/Replace admiten ocurrencias literales con distinción de mayúsculas y minúsculas,
ámbitos de selección/página actual/todas las páginas, sustitución actual y Replace
All atómico. Los tokens de ámbito sobreviven a la navegación de resultados propia y rechazan intención obsoleta
de origen o manual. Los seis bindings nativos exponen las mismas operaciones de controlador
y las mismas devoluciones de llamada reactivas de documento/selección. El texto coincidente no admitido rechaza
todo el lote de origen. La salida de sustitución del núcleo coincide con 18 casos nativos de intervalo Characters
y se reabre en Visio 16; el recorrido del cuadro de diálogo nativo, la sustitución de texto enriquecido,
el plegado de mayúsculas y minúsculas y la coincidencia de palabra completa siguen abiertos. Las comprobaciones de UI compartida y la
ejecución completa de 861 casos en el navegador pasaron (146 activos, 715 capturas nativas opcionales omitidas).
Los handles nativos instalados ejercitan los mismos planes de sustitución y hooks reactivos.
Una condición de carrera adicional reproducida en la propiedad de la cancelación se corrigió y se cubre con
41 comprobaciones enfocadas de controlador/adaptador. Las compilaciones de producción, los seis flujos de trabajo de sustitución
en el navegador y el consumidor instalado final de nueve tarballs pasaron de nuevo
tras esta corrección.

El SVG estático ahora aplica la política de grosor cero medida sin cambiar el ancho
bruto de origen: el grosor cero nativo se exporta a 0.75 puntos, mientras que las líneas finas no nulas
se mantienen literales. Doce casos nativos pasan por el núcleo y el exportador DOM compartido,
incluidas las variantes de remate punteado y los retrocesos de punta de flecha rellena. Esto no establece
la equivalencia nativa de líneas finas en vivo, en trama ni en impresión.

## Patrones de pintura, transparencia y guiones nativos, 2026-10-09 {#paint-patterns-transparency-and-native-dashes-2026-10-09}

El menú Line compartido ahora expone No Line y los patrones integrados. Fill & Line
ofrece los patrones de relleno 0-24, el color de fondo, los patrones de línea 0-23 y la transparencia del relleno de primer plano/
fondo más la transparencia de la línea. Confirma los campos modificados
como una edición de selección, conservando los valores mixtos sin tocar y los bytes exactos de deshacer.
Los seis handles nativos usan la API de edición genérica existente y los hooks reactivos.

El núcleo conserva las celdas protegidas, los estilos no relacionados, el texto y la geometría; la transparencia
usa el redondeo nativo al medio por ciento. Se admiten los temas sólidos heredados ordinarios.
Las ediciones activas de transparencia de degradado o de fondo requieren una sustitución explícita de la pintura.
La evidencia nativa de edición/reapertura abarca 54 casos en tres escalas de dibujo. Por separado,
432 casos SVG nativos establecen las longitudes de guion integradas y la asignación de remates en todos los
patrones, tres remates, dos grosores de trazo y tres escalas. Los puntos cuadrados conservan
su longitud fija de 0.01 puntos. La igualdad de trama completa, los patrones de línea personalizados y
todo el comportamiento de edición de degradados quedan fuera de esta evidencia. Las regresiones de núcleo/UI,
las comprobaciones estrictas, los bindings nativos, las compilaciones de producción y las comprobaciones del consumidor instalado de nueve tarballs
pasaron. Los seis montajes nativos instalados verificaron todos los patrones de relleno
admitidos, la opacidad bruta, No Line seguido del patrón 23, los eventos del documento, la
selección conservada y el deshacer exacto a nivel de bytes. Seis flujos de trabajo enfocados de propiedades de pintura en el navegador
pasaron; la ejecución completa de producción pasó 140 comprobaciones activas con 715
casos de captura nativa opcionales omitidos y sin fallos, en 7.4 minutos.

Desde 2026-12-27 se dibujan los patrones que un dibujo define por sí mismo: patrones de línea, patrones de
relleno y extremos de línea cuya celda contiene 254 y `USE("name")`. El núcleo lee el maestro nombrado
cuando el dibujo tiene uno (`custom-patterns.ts`, en el fragmento con el resto del código que solo algunos
dibujos necesitan) y añade las repeticiones a la geometría de la forma como contornos, siguiendo los
`PatternFlags` del maestro tal como se midieron en Visio 16 (`custom-patterns-native.md`): los patrones de
relleno empiezan abajo a la izquierda del cuadro que rodea todas las secciones que muestra la forma, y los
patrones de línea cruzan en línea recta un hueco de la línea. Lo que los patrones pueden añadir está
limitado por forma, página y dibujo. Un patrón que supera un límite deja la pintura simple, con un aviso.
Las celdas y los maestros se conservan tal cual al guardar. Las diferencias pendientes están en la lista
de comprobación de paridad.

## Text Tool de tamaño fijo y texto lógico, 2026-10-09 {#fixed-size-text-tool-and-logical-text-2026-10-09}

Home Text Tool e Insert Text Box ahora comparten un borrador de texto simple en un cuadro arrastrado
de tamaño fijo. Los clics en formas existentes muestran los controles de edición de texto. La creación de rectángulos,
elipses y líneas comparte la intención capturada, la aceptación atómica del origen y el
historial de selección creada. Los cambios de página, origen, selección, zoom, visibilidad y
cancelación reemplazan los borradores de dibujo obsoletos y la creación pendiente.
Todos los bindings nativos reciben esta UI compartida; los seis handles genéricos `applyEdits()`
también aceptan el comando `create-text-box` con texto obligatorio.

El núcleo es responsable de la creación del origen, los estilos de texto predeterminados guardados, la planificación de la geometría y la
admisión de dependencias/protección. Los cuadros de texto nuevos establecen explícitamente `FillPattern=0`
y `LinePattern=0`; el color de línea por sí solo no puede habilitar su contorno. La sustitución
de texto simple respeta `LockTextEdit` efectivo y rechaza las dependencias de texto
afectadas o desconocidas. El texto lógico de VSDX quita un marcador de párrafo terminal estructural
conservando los caracteres LF finales intencionales y los párrafos en blanco con estilo;
el comportamiento del VSD heredado no cambia.

Insert > New Page expone el comando de origen de página en blanco existente en la pestaña
Insert. La evidencia nativa de texto lógico abarca diez entradas guardadas y cuarenta salidas
del escritor del núcleo, incluido el reguardado/reanálisis nativo. Un oráculo independiente de la API nativa de cuadro fijo de 24 casos
verifica los estilos guardados predeterminados y personalizados Text Only/Arial 18 pt en tres
escalas de dibujo, la salida real del núcleo y la reapertura nativa. Las comprobaciones de núcleo/UI, estrictas,
los bindings nativos, las compilaciones de producción y los flujos de trabajo de los seis paquetes instalados
pasaron. La suite completa de producción en el navegador pasó 134 comprobaciones activas con 715
capturas nativas opcionales omitidas, incluidos los seis flujos de trabajo de Text Tool y de cambio de tamaño.
Los valores predeterminados de la GUI de Text Tool, el dimensionamiento automático,
los valores predeterminados más amplios de plantilla/tema, la edición de contenido de texto enriquecido, los gestos de giro de
texto y la disposición de texto completa de Visio siguen sin verificarse. Véase
[verificación](/verification) para la evidencia acotada.

## Redimensionado anclado y Size & Position numérico, 2026-10-09 {#anchored-resize-and-numeric-size-position-2026-10-09}

La herramienta de puntero compartida ahora expone ocho controladores de cambio de tamaño de selección única.
El núcleo calcula el ancla opuesta fija a lo largo de los ejes locales girados/reflejados
guardados y demuestra las dimensiones de origen resultantes, los anclajes locales proporcionales y
las cachés dependientes antes de mutar. La vista previa cambia solo el marco de selección;
al soltar es una transacción de historial. Los comandos `resize-shape` existentes sin
ancla conservan su comportamiento de anclaje de giro fijo.

View > Task Panes > Size & Position edita X/Y y las dimensiones en pulgadas de dibujo
y el ángulo en grados en sentido antihorario. Intro o la pérdida de foco confirma un campo válido;
la entrada con el valor actual exacto conserva bytes/fórmulas/historial. Los borradores sobreviven a
renderizados no relacionados con el mismo origen/selección. Una intención más reciente de origen/página/selección
y la cancelación reemplazan las ediciones pendientes. El mismo componente compartido
proporciona estos controles a los seis bindings.

La admisión se limita a hojas 2D ordinarias, locales, sin capa y sin pegar con respaldo de origen.
Las celdas protegidas, las fórmulas inseguras, los anclajes locales protegidos no proporcionales,
los cambios de giro/volteo dependientes de las dimensiones y los campos de texto afectados pueden rechazar
de forma atómica. Los grupos, patrones, objetos externos, el cambio de tamaño de varias formas, la vista previa de
cambio de tamaño de contenido completo, el ajuste, los gestos con modificador de proporción, la entrada numérica de
fórmula/cadena de unidades y la edición de posición de anclaje siguen abiertos. La evidencia nativa de origen y reapertura
se registra en [verificación](/verification); no establece el comportamiento completo de
Visio ni la paridad visual. (Actualización 2026-10-30: el cambio de tamaño de varias selecciones, el cambio de tamaño anclado
de grupos locales planos y el ajuste al mover con la omisión mediante Alt han llegado; los miembros de grupo anidados,
girados y de plantilla, los gestos con modificador de proporción y las indicaciones de alineación al cambiar de tamaño
siguen abiertos. Véase `docs/project/parity-checklist.md`.)

## Dibujos en blanco y gestos de puntero, 2026-10-09 {#blank-drawings-and-pointer-gestures-2026-10-09}

File > New > Blank Drawing, Ctrl+N y los seis handles nativos crean un VSDX editable
de una página mediante el ciclo de vida de carga compartido. El núcleo es responsable de la generación del paquete,
los valores predeterminados declarados de fuente/estilo y las dimensiones físicas de la página. Visio 16 nativo abre
y vuelve a guardar los ejemplos en blanco y con rectángulo en tres tamaños de papel. Las plantillas, las galerías de temas
y los tipos adicionales de documento New siguen abiertos.

La herramienta de puntero ahora previsualiza y confirma movimientos de una o varias formas 2D locales
en un solo paso de historial. El arrastre en una página en blanco admite un marco de selección de cierre completo
con modificadores aditivos. Los cambios de origen/página/selección cancelan los gestos y la aceptación
pendiente del origen. Los destinos protegidos rechazan el movimiento completo. Los patrones, grupos,
capas, objetos externos y conectores pegados siguen fuera del movimiento con puntero;
los controladores de tamaño ahora tienen la prueba acotada independiente descrita arriba; el enrutado
sigue sin admitirse. (Actualización 2026-10-30: los conectores pegados ahora siguen a una forma movida y
los conectores en ángulo recto se enrutan alrededor de las formas colocadas en su camino
(`edit-connector-follow.ts`, `edit-connector-reroute.ts`), y las instancias de patrón se mueven y
se redimensionan de forma nativa; los conectores de archivos guardados por Visio siguen rechazándose para ediciones de geometría.)

Los lotes de eliminación pura ahora permiten referencias totalmente dentro del conjunto quitado.
Las referencias retenidas, los metadatos y los registros Connect siguen rechazándose, con todas las
protecciones de destino comprobadas antes de mutar. La eliminación nativa y la reapertura de Cut/Paste del núcleo
cubren nueve casos en tres escalas de dibujo. Las transacciones mixtas de edición/eliminación
conservan la política secuencial anterior; la reparación de conectores sigue abierta.

## Portapapeles de formas, 2026-10-09 {#shape-clipboard-2026-10-09}

Copy, Cut y Paste ahora funcionan mediante el componente web compartido y cada
handle de binding nativo. Home, los menús contextuales, Tell me, el teclado y los eventos del portapapeles nativo
usan un único adaptador DOM. El núcleo captura el XML de origen en un worker; al pegar
se valida la carga real, se asignan ID/nombres nuevos y se selecciona el resultado
en un paso de historial. Cut elimina solo tras una escritura correcta en el portapapeles.
El acceso denegado, la eliminación protegida y las acciones reemplazadas tienen una respuesta explícita.
Los campos de texto conservan el comportamiento nativo del portapapeles.

Es compatibilidad del visor con el portapapeles de formas mediante una carga `text/plain` acotada
y con versión. No es interoperabilidad nativa con el portapapeles de Microsoft Visio. Las hojas 2D
ordinarias, locales y sin pegar capturadas sobreviven a las ediciones o la eliminación de sus originales.
Pegar requiere definiciones de fuente/estilo/tema y ajustes de página coincidentes, el número ordinal,
el contexto de fondo y la proporción del dibujo. Los grupos, patrones, capas, contenido externo,
referencias fuera de la selección y fórmulas no admitidas siguen rechazándose. Paste
Special, la importación de recursos, la colocación entre escalas y la cascada de pegado nativa siguen
abiertos. Véanse la [API](/es/api#shape-clipboard) y el
[registro de verificación](/verification) para el contrato y la evidencia precisos.

## Format Painter y Change Case, 2026-10-09 {#format-painter-and-change-case-2026-10-09}

Home > Clipboard > Format Painter copia el relleno de la única forma seleccionada
(color sólido, patrón clásico, color de fondo, transparencia o No Fill),
la línea (color, grosor, patrón, transparencia) y el formato de texto (fuente, tamaño,
color, negrita, cursiva, subrayado, tachado, alineación, sangría izquierda y
viñetas) como las ediciones existentes de forma completa `format-shape` y `format-text`.
Un clic se aplica una vez a la siguiente selección (una forma o una selección múltiple);
un doble clic lo mantiene activado hasta Escape u otro clic en el botón. El
botón muestra su estado pulsado mientras está armado, y cada aplicación es una transacción
atómica y deshacible. El formato de texto procede del primer tramo y del primer párrafo y
se aplica a todo el texto de destino, de modo que las diferencias por tramo no se copian.
Un destino sin texto recibe solo el formato de relleno y línea, porque la edición de formato de texto
del núcleo se niega a crear un elemento Text.
Los degradados, las puntas de flecha, las sombras, el redondeo y los efectos de tema todavía no tienen comando de edición
y no se copian; el anuncio y la información sobre herramientas indican qué se omitió.
Los orígenes y destinos siguen la admisión de formato existente (formas hoja locales
sin patrones, grupos, imágenes externas ni capas), y las fuentes ya deben estar
declaradas en el dibujo.

Home > Font > Change Case ofrece Sentence case., lowercase, UPPERCASE, Capitalize
Each Word y tOGGLE cASE. La conversión es la función neutral al formato
`changeTextCaseRanges` de `ooxml-core/text`; el comando de Visio emite
tramos `replace-text-ranges` divididos en cada límite de tramo y de línea, de modo que los tramos enriquecidos
conservan su propio formato y marcadores en lugar de aplanarse. Los campos,
las formas sin elemento Text local y las demás negativas de edición de intervalos se
informan con honestidad. La conversión de mayúsculas y minúsculas es por punto de código con contexto de oración
y de palabra; las excepciones propias de Visio (por ejemplo, su detección de oraciones tras
abreviaturas) no se reproducen exactamente.

Evidencia: `text/change-case.test.ts` del núcleo, `visio/ui/change-case.test.ts` y
`visio/ui/format-painter.test.ts` (edición, guardado y reanálisis), y `viewer-format-painter.test.ts`
de la UI compartida. Aún no comprobado con guardado/reapertura nativos de Visio.

## Formato de Inicio, selección y disposición, 2026-10-09 {#home-formatting-selection-and-arrangement-2026-10-09}

La cinta Inicio ahora enruta familia y tamaño de fuente, aumentar/disminuir tamaño, negrita, cursiva,
subrayado, tachado, color de fuente, viñetas, sangría, alineación horizontal y vertical
del texto (incluida la justificación), relleno sólido, color y grosor de línea, y Traer
al frente/Avanzar y Enviar al fondo/Retroceder mediante ediciones respaldadas por el origen.
Los seis bindings usan el mismo componente web, worker, historial y ruta de exportación VSDX.
Las suscripciones de estado de React y Vue también siguen el reemplazo del visor; el estado reactivo
nativo sigue disponible en React, Vue, Angular, Svelte y Solid, con suscripciones
en vanilla.

La selección múltiple ordenada es compartida por los seis bindings, con clics aditivos,
Seleccionar todo, Escape, eventos `selection-change` inmutables y hooks de estado nativos.
El formato y la eliminación se aplican de forma atómica a la selección. Seis acciones de alineación
usan la primera forma seleccionada como referencia. El espaciado horizontal y vertical
usa huecos de borde iguales, ordenados por los centros de las formas, con desempate por el orden de selección.
La disposición admite actualmente formas hoja locales ordinarias con pins guardados,
con exclusión de grupos, plantillas, formas en capas y conectores pegados. Un destino protegido
rechaza todo el lote. Los paneles de edición de un solo destino y los comandos de orden de apilamiento
siguen deshabilitados con selección múltiple.

El formato admite actualmente formas hoja locales ordinarias. El formato de texto
de toda la forma actualiza las filas efectivas de carácter/párrafo y conserva los
marcadores de ejecución mixtos, los bits de estilo no relacionados y los campos en caché admitidos. Las operaciones de carácter,
párrafo y verticales validan sus propias secciones de origen afectadas.
Los pasos de tamaño de fuente exigen un tamaño uniforme; el selector de tamaño explícito puede dar formato
a texto de tamaños mixtos. Las fuentes ya deben estar declaradas en el dibujo. Las celdas protegidas,
las filas ambiguas, la herencia no admitida y las dependencias de fórmula afectadas
rechazan la transacción. Las ediciones del orden de apilamiento admiten hermanas locales
ordinarias de nivel superior en la banda de visualización cero; las capas, plantillas,
grupos, formas externas y dependencias dinámicas o de contenedor quedan fuera de ese alcance de edición. Las cargas útiles del paquete
que no se tocan se conservan, y las ediciones correctas participan en deshacer/rehacer.

Duplicar está disponible en el menú Pegar de Inicio, en el menú contextual de la forma, en Tell me,
con Ctrl+D y con el método `duplicateSelection()` de cada binding nativo. El núcleo clona
el XML de formas hoja 2D locales admitidas y sin pegar con ID y nombres nuevos, conserva el orden
de apilamiento original y reasigna las referencias admitidas entre las formas copiadas. Los desplazamientos
nativos son 0.33 pulgadas de dibujo a la derecha y hacia abajo, con independencia de la escala de la página. Las copias pasan a ser
la selección en una sola transacción deshacible; la intención de selección más reciente del usuario prevalece sobre
el trabajo pendiente o la restauración del historial. Los grupos, plantillas, capas, formas externas y
dependencias de fórmula no admitidas siguen fuera de la admisión de duplicado.

Evidencia: `edit-formatting.test.ts` y `edit-shape-order.test.ts` del núcleo, `viewer-formatting.test.ts`
y `viewer-arrangement.test.ts` de la UI compartida, `state-lifecycle.test.ts` de los seis
bindings, y los flujos de navegador `ribbon-formatting.spec.ts` y
`multi-selection.spec.ts`. Las comprobaciones de guardar y reabrir con Visio 16 nativo cubren las celdas
de formato y las cuatro acciones de apilamiento en tres escalas de dibujo, las ocho
acciones de disposición en tres escalas y 34 casos de solapamiento/desempate de distribución.
El [registro de verificación](/verification) describe el alcance exacto y los límites
numéricos. La compatibilidad visual y de archivos nativa en general sigue sin demostrarse.

Agrupar y Desagrupar están disponibles en Inicio > Organizar > Agrupar, en el menú contextual
de la forma, en Tell me, con Ctrl+Mayús+G y con Ctrl+Mayús+U. La edición `group-shapes` del núcleo envuelve
dos o más árboles 2D locales de nivel superior admitidos en una hoja nueva `Type="Group"` cuyo
pin, ancho y alto delimitan los cuadros de alineación rotados de los miembros, la coloca en la posición de
apilamiento del miembro situado más arriba y reescribe solo los pins de los miembros en pulgadas locales del grupo.
`ungroup-shape` devuelve los miembros directos a coordenadas de página a través del pin, la rotación y los giros
del grupo (los ángulos y las celdas de giro se recomponen exactamente) y
convierte las fórmulas de miembro de escalado de grupo nativas, como `Sheet.N!Width*0.5`, a sus
valores en caché. La transformación en el espacio de página analizada de cada miembro no cambia con ninguna de las dos
ediciones. Un grupo de nivel superior se puede mover (arrastrando con el puntero o con el panel Tamaño y posición) como
una sola hoja; el primer clic en un miembro selecciona su grupo más externo y un segundo
clic subselecciona un nivel más profundo, como en Visio. Ambas ediciones son transacciones únicas deshacibles y el nuevo grupo, o los
antiguos miembros, pasan a ser la selección.
Se rechazan las plantillas, las líneas y otras hojas 1D, los objetos externos, los miembros
en capas, LockGroup u otra protección activa, las fórmulas que leen el pin de un miembro
(o, al desagrupar, su rotación y giros), las fórmulas de miembro dinámicas o que hacen referencia a la página, las referencias al grupo eliminado y los grupos con geometría o
texto propios. Los miembros se escriben con valores simples en lugar de las fórmulas de
escalado de grupo de Visio, de modo que redimensionar o girar un grupo sigue sin admitirse aquí
(Actualización 2026-10-30: el redimensionado anclado y la rotación de grupos planos ya funcionan, `edit-group-resize.ts`
y `edit-group-rotation.ts`; los giros y los grupos anidados siguen sin admitirse)
y el comportamiento nativo de Visio al redimensionar estos grupos no está verificado; Agregar al
grupo, Quitar del grupo, el comportamiento de contenedor y la aceptación nativa al guardar y reabrir
siguen abiertos. Evidencia: `edit-group.test.ts` y `ui/shape-group.test.ts` del núcleo,
`viewer-grouping.test.ts` de la UI compartida.

La funcionalidad pendiente incluye la interoperabilidad nativa con el portapapeles, una admisión
más amplia de la disposición, las invalidaciones y sustituciones de plantillas, el enrutamiento
y pegado de conectores, la edición de texto por rango de caracteres, las fuentes y efectos de tema, los efectos de bisel y 3D, los comandos de la pestaña Datos, los conjuntos de reglas de Visio y la revisión ortográfica, y
las demás capacidades marcadas como ausentes más abajo.

El alcance del apilamiento sigue las
[bandas DisplayLevel](https://learn.microsoft.com/en-us/office/client-developer/visio/displaylevel-cell-shape-layout-section)
documentadas por Microsoft y rechaza las búsquedas dinámicas de contenedor cuyos resultados dependen del
[orden z del contenedor](https://learn.microsoft.com/en-us/office/client-developer/visio/containersheetref-function).

## Bisel, rotación 3D, Embellishment y puntas de flecha del tema, 2026-10-30 {#bevel-3-d-rotation-embellishment-and-theme-arrowheads-2026-10-30}

Efectos > Bisel y Efectos > Rotación 3D están habilitados y escriben las celdas de Visio. La evidencia procede de
Visio 16 mediante COM (nombres de celda, rangos) y de su exportación de trama (lo que dibuja Visio); la
exportación SVG propia de Visio ignora ambos efectos.

- Bisel escribe `BevelTopType` (1-12), `BevelTopWidth` y `BevelTopHeight` (6 pt, como puntos con la
  unidad `PT`). La numeración es el orden de la galería, leído de renders de los tipos 1-12: 1 Circle,
  2 Relaxed Inset, 3 Cross, 4 Cool Slant, 5 Angle, 6 Soft Round, 7 Convex, 8 Slope, 9 Divot,
  10 Riblet, 11 Hard Edge, 12 Art Deco (identificados a ojo a partir de los renders; 1, 2 y 5 son
  seguros, el resto sigue el orden de la galería). El renderizador lo aproxima con una superposición
  de iluminación difusa SVG (`render-bevel.ts`): luz desde arriba a la izquierda, invertida para los dos tipos
  de bisel interior, un perfil más estrecho para los tipos duros. No reproduce los perfiles, materiales,
  contorno ni la extrusión que Visio dibuja cuando se combina un bisel con rotación, y la intensidad
  cambia ligeramente con el zoom. Un bisel inferior o un contorno se lee y se informa, pero no se dibuja. Una
  celda de bisel `Themed` no se lee del tema: los temas de Visio 16 instalados (Office Theme,
  Facet, Organic y otros) llevan `a:sp3d` solo con colores de extrusión y contorno, sin
  `a:bevelT`.
- Rotación 3D escribe `RotationXAngle`, `RotationYAngle`, `RotationZAngle` y `Perspective`
  (radianes con la unidad `DEG`). Los nueve ajustes preestablecidos usan ángulos propios con los nombres
  de la galería de Office; los ángulos exactos de los ajustes de Visio no están verificados. El dibujo es una proyección paralela alrededor
  del centro de la forma (`visioRotation3dMatrix`), comprobada con la exportación de trama de Visio: X comprime
  el ancho, Y el alto, X con Y inclina de modo que el lado derecho desciende, Z gira en sentido antihorario, y
  `RotationType` de 0 a 2 se dibujan igual. El escorzo de la perspectiva y la extrusión no se dibujan (un
  ajuste de perspectiva se dibuja en paralelo y la exportación a PDF lo indica); `KeepTextFlat` mantiene el texto
  fuera de la transformación, y su sombra sigue la regla de `flat-text-shadow-native.md`. Las formas hijas de un grupo no giran con él.
- La exportación a PDF omite la superposición de bisel y lo informa; la matriz de rotación se exporta. La exportación SVG
  incluye ambas aproximaciones.
- Embellishment: `EmbellishmentIndex` es una celda de página que no cambia ninguna celda de forma resuelta en Visio 16
  (se fijó en 0-4 en una forma con tema y después se leyeron relleno, línea, sombra, bisel y resplandor). En la parte del tema el
  número es un atributo `embellishment` de cada `vt:variationStyleScheme` (valores 1, 2 y 3 en
  las cuatro variantes del Office Theme), de modo que Bajo, Medio y Alto como 1, 2 y 3 es coherente con
  el archivo. No hay geometría decorativa que dibujar a partir de la celda; lo que cambian las variantes (los índices de estilo de relleno,
  línea y efecto) ya está resuelto. No se pudo accionar de forma desatendida lo que hace Visio con `VariationStyleIndex` cuando
  se usa su galería Embellishment.
- Puntas de flecha del tema: los temas de Visio 16 instalados no llevan `a:headEnd` ni `a:tailEnd` en el
  esquema de conectores y las celdas de flecha de un conector con tema son números literales. Un
  `BeginArrow` o `EndArrow` `Themed` toma el código y el tamaño de `vt:lineEx` del tema, solo en conectores
  enrutados y con `QuickStyleType` 3; Visio ignora `a:headEnd` y `a:tailEnd` (medido el
  2026-12-27, `src/core/visio/__fixtures__/theme-paint-native.md`).

## Perspectiva, extrusión, contorno y biseles con tema, 2026-10-31 {#perspective-extrusion-contour-and-themed-bevels-2026-10-31}

La evidencia procede de Visio 16 mediante COM (nombres de celda, semántica de valores) y de su exportación de trama. El renderizado
sigue sin ser idéntico píxel a píxel al de Visio: los números siguientes son ajustes a un puñado de renders.

- Celdas: `BevelDepthSize` (longitud, PT) y `BevelDepthColor` (extrusión), `BevelContourSize` y
  `BevelContourColor`, además de las celdas de la entrada anterior. `BevelBottomType/Width/Height` también
  existen. `RotationType` 0, 1 y 2 se renderizan igual. Visio dibuja profundidad y contorno solo cuando
  `BevelTopType` es 1-12 (una profundidad en una forma sin bisel superior, o un contorno solo, no cambió nada
  en la exportación), incluso con un bisel de tamaño cero, de modo que el lector conserva un bisel de tamaño cero como el
  marcador "sólido". Un bisel inferior solo, o junto con el bisel superior, no cambió nada en una forma vista de frente.
- Perspectiva: `Perspective` es un campo de visión, limitado a 120 grados. Medido en formas de 3x2 in, 6x2 in,
  1.5x1 in y 3x6 in a 30, 60 y 100 grados, las escalas de los bordes cercano y lejano siguen
  `f / (f - z)` con `f = 6.36 in / tan(fov / 2)`, con independencia del tamaño de la forma, con el centro
  de la forma fijo. RotationXAngle es un giro alrededor del eje vertical (positivo acerca el lado derecho)
  y RotationYAngle alrededor del eje horizontal (positivo acerca la parte superior), y después
  RotationZAngle en el plano de la página. Es una rotación rígida, de modo que la antigua matriz paralela es su
  caso `f -> infinity` (con prueba unitaria). Una forma con perspectiva o extrusión se dibuja a partir de su contorno
  proyectado y aplanado (`solid-3d.ts`, `render-solid.ts`), de modo que el contorno son polilíneas.
- Todas las secciones rellenas son una sola área par-impar (`hole-effects-native.md`): un agujero tiene paredes en su interior, y
  las paredes cambian de lado donde los contornos se cruzan (`extrusion-walls.ts`, hasta 1.000 aristas y 4.000 tramos
  entre cruces por forma, y 250 millones de pares de aristas comparados por página; pasado ese límite cada contorno
  cuenta como macizo, con un aviso). Los sólidos pueden usar 50.000 trazados por página, además de sus otros 60.000 nodos.
- Extrusión: se aleja del observador; el contorno trasero es la misma forma en `z = -depth`, y las
  caras laterales visibles se descartan por orientación y se pintan de lejos a cerca. Los desplazamientos coinciden con Visio en los ángulos
  medidos (profundidad 30 pt, 35 grados: 0.4 in * sin 35 in en la imagen). El brillo lateral es un ajuste a cuatro
  renders (derecha oscura, arriba ligeramente oscura, abajo clara), no la iluminación de Visio; Visio sombrea las
  caras con un degradado y respeta `BevelLightingType`/`BevelMaterialType`, que no se leen.
- Contorno: se dibuja como la silueta extruida trazada al doble del tamaño del contorno bajo las caras.
- Biseles con tema: un `BevelTopType`, `BevelTopWidth`, `BevelTopHeight`, `BevelContourSize`
  o `BevelContourColor` con valor `Themed` se lee del `a:sp3d` del estilo de efecto seleccionado (los nombres de ajuste preestablecido de `bevelT`
  se asignan a los tipos 1-12 por el orden de la galería, `contourW`, `contourClr` con `phClr` como relleno de la forma). Los
  temas incluidos con Visio 16 (se comprobó Facet) tienen `a:sp3d` solo con `extrusionClr` y
  `contourClr`, de modo que con ellos no se dibuja nada; un tema con `bevelT` tiene prueba unitaria sobre un
  tema generado, sin evidencia de archivos reales.
- UI: la galería de Rotación 3D incorpora Perspective Above, Below, Heroic Left y Heroic Right con
  ángulos propios (sin verificar con la galería de Visio); la sección Efectos del panel Formato de forma tiene
  campos de profundidad 3D y de tamaño de contorno (los colores se pueden fijar mediante la edición pero aún no tienen
  control en el panel).
- La exportación a PDF dibuja el contorno proyectado, la extrusión y el contorno como trazados ordinarios e informa de que
  el texto y las imágenes usan una proyección paralela; la superposición de iluminación del bisel sigue omitiéndose y
  se informa.
- Sigue abierto: perfiles e iluminación del bisel, materiales, degradados de las caras laterales, el
  efecto de un bisel inferior (ninguno visible desde el frente), girar las formas hijas con un grupo, la perspectiva para texto
  e imágenes.

## Perfiles de bisel, iluminación, la galería de rotación de Office y contenido proyectado, 2026-10-31 {#bevel-profiles-lighting-the-office-rotation-gallery-and-projected-content-2026-10-31}

La evidencia procede de Visio 16 mediante COM (celdas, exportación de trama) y de PowerPoint mediante COM (las
cámaras preestablecidas de Office). El renderizado sigue sin ser idéntico píxel a píxel al de Visio.

- Galería de Rotación 3D: la galería de Visio no es accesible mediante COM, de modo que sigue la galería
  de Office. El objeto `ThreeD` de PowerPoint da cada `presetCameraType` de ECMA-376 como X, Y, Z y un
  campo de visión (45 grados para las cámaras de perspectiva, 80 para las heroicas extremas, ninguno para
  las paralelas). Al renderizar el mismo triángulo en ambos productos con los mismos números se comprobó
  que `RotationXAngle` y `RotationZAngle` de Visio son los negativos de `RotationX` y
  `RotationZ` de PowerPoint y que `RotationYAngle` es igual, de modo que los ajustes se almacenan como
  (-X, Y, -Z) con `Perspective` como campo de visión (`rotation-presets.ts`). La lista es ahora
  No Rotation, Isometric Left Down, Right Up, Top Up y Bottom Down, Off Axis 1 y 2 (Left,
  Right, Top), y el conjunto Perspective (Above, Below, Left, Right, Relaxed, Relaxed Moderately,
  Contrasting Left y Right, Heroic Left y Right, Heroic Extreme Left y Right). Los ángulos
  inventados anteriormente (Off Axis Left y Right, perspectivas de 60 y 90 grados) han desaparecido. Las cámaras
  oblicuas leen 0, 0, 0 y no tienen una forma en celdas de rotación, de modo que no se ofrecen. No verificado: los
  valores que escribe Visio al hacer clic en su propia galería, y el orden exacto de la galería.
- Iluminación del bisel: `BevelLightingType` toma de 0 a 16 en Visio 16; 0, 1 y 16 se renderizan igual y
  de 2 a 15 son las otras luces de la galería. Para cada una se midieron la cara y las cuatro facetas de un bisel Angle
  frente al relleno sin iluminar, y `bevelLight` les ajusta una luz direccional y un
  término ambiental (`bevel-shading.ts`). Los colores de las luces (cálido, frío) se ignoran;
  las entradas que saturan a blanco en Visio se limitan. `BevelMaterialType` 7 es plano (sin sombreado),
  de 9 a 11 elevan la cara hacia el blanco y suavizan el sombreado, 8 se renderiza en blanco (se informa y se dibuja como
  el valor por defecto), el resto se parecen al valor por defecto. `BevelLightingAngle` no cambió la exportación.
  (Actualización 2026-12-27: sí la cambia con un tipo de iluminación de 1 a 15, véase la sección siguiente.)
- Perfiles de bisel: cada uno de los 12 tipos tiene un perfil de altura h(t) moldeado a ojo a partir de exportaciones de un
  bisel de 0.3 in (caracteres convexo, cóncavo, escalonado, acanalado). El filtro SVG desenfoca el alfa de la forma,
  lo asigna mediante una tabla que deshace la curva en S del desenfoque para obtener la altura del perfil
  (`bevelHeightTable`), e ilumina eso con `feDiffuseLighting`; solo se dibuja la desviación
  respecto de la cara. Esto sustituye la superposición desenfocada fija. Las esquinas son redondeadas, no a inglete, y la
  intensidad aún depende un poco del zoom (la iluminación SVG trabaja sobre píxeles de dispositivo; se supone un valor nominal de 96 por
  pulgada).
- Texto e imágenes bajo perspectiva: una matriz afín ajustada por mínimos cuadrados a la proyección
  del cuadro de la forma, anclada en el centro (`projectionMatrix`). Sigue el escorzo y la
  inclinación pero no la convergencia, de modo que el contenido puede quedar ligeramente fuera del contorno proyectado
  en las esquinas. Una rotación paralela sigue siendo exacta. El informe de PDF lo indica.
- Grupos: los hijos de un grupo con rotación 3D se envuelven en la misma matriz ajustada, de modo que giran
  con él (exacto para una rotación paralela, una aproximación bajo perspectiva). La rotación propia de un hijo
  se compone en su interior. Los grupos anidados se componen por anidamiento. (Actualización 2026-12-27: Visio
  ignora la rotación propia del hijo, véase la sección siguiente.)
- La exportación a PDF sigue omitiendo el sombreado del bisel (el informe ahora indica perfiles e iluminación) y exporta las
  matrices ajustadas y los contornos proyectados.
- Sigue abierto: los valores de la galería propia de Visio, los ajustes oblicuos, los perfiles de bisel exactos y las esquinas a inglete,
  los colores de las luces, el material 8, la proyección punto a punto de texto, imágenes y hijos de grupo,
  una intensidad independiente del zoom.

## Caras del bisel, grupos girados y orden de profundidad, revisados frente a Visio 16, 2026-12-27 {#bevel-faces-turned-groups-and-depth-order-checked-against-visio-16-2026-12-27}

Medido en exportaciones PNG de Visio 16 de dibujos generados
(`__fixtures__/bevel-scene-native.*`, grabados por `scripts/office/visio/record-visio-bevel-scene.ps1`,
y otras páginas con cada tipo, luz, material y tamaño que no se han incluido en el repositorio). Donde
esta sección y las anteriores difieran, vale esta.

- **Caras negras.** En Chromium la mayoría de las formas biseladas tenían una cara casi negra, o una blanca
  con las luces 5 a 8, 11, 14 y 15. Chromium toma la altura de una luz SVG a través de la transformación del
  elemento como la media de las escalas x e y, que es 0 bajo el volteo en y de la página, de modo que la cara
  no recibía luz con ningún zoom, tamaño ni tipo; resvg y librsvg dibujaban correctamente el mismo archivo.
  Además multiplica `surfaceScale` por la unidad de usuario, lo que hacía las pendientes medidas en pulgadas
  96 veces demasiado pronunciadas: el anillo negro dentro del borde, que Visio no dibuja. El filtro ahora se
  ejecuta en píxeles de página sin reflejar (`bevel-lighting.ts`), por lo que ya no depende del zoom. Con la
  luz predeterminada las caras están a 7 de 255 como máximo de Visio para cada tipo en Chromium (1, 2 y 3
  píxeles de dispositivo), resvg y librsvg. Firefox y Safari no se probaron.
- **Dirección de la luz.** La luz gira y se voltea con la forma y sus grupos. `BevelLightingAngle` la gira en
  sentido horario cuando `BevelLightingType` es de 1 a 15 y no hace nada sin uno. Las luces que oscurecen la
  cara ahora lo hacen.
- **Perfiles.** Los 12 perfiles de altura se integran a partir del brillo de un bisel de 0.5 in. Cross,
  Convex, Slope, Soft Round, Hard Edge, Riblet, Divot y Art Deco tenían antes una forma errónea. Un bisel más
  ancho que la mitad de la forma se corta en el centro, como en Visio. La exportación a PDF de imágenes 3D de
  Word usa los mismos perfiles; solo se midieron en Visio.
- **Los grupos girados son una sola escena.** Cada miembro se proyecta punto por punto en torno al centro del
  grupo con la cámara del grupo. La rotación propia de un miembro, y la de un grupo interior, se ignora, de
  modo que los paneles ya no se giran dos veces. `Perspective` por sí sola convierte un grupo en una escena.
  `KeepTextFlat` cuenta solo para el texto propio del grupo (`scene-3d.ts`).
- **Profundidad.** Los miembros con bisel superior conservan su extrusión en la escena; la profundidad de un
  grupo no se transmite. `DistanceFromGround` levanta una forma hacia el observador antes del giro y se suma a
  través de los grupos. Si hay un sólido entre los miembros, el más cercano cubre al más lejano sea cual sea
  el orden de dibujo; los miembros planos conservan su orden, y un sólido apoyado en uno plano se queda sobre
  él. Girado más de 90 grados, la parte trasera de un sólido se cierra con un relleno más oscuro. Las caras
  laterales ocultas por la perspectiva se omiten, y su brillo sigue un ajuste a 16 giros.
- La exportación a PDF sigue la proyección, la profundidad y el orden. Sigue omitiendo la luz del bisel y lo
  dice. El material 7 no dibuja bisel, mientras que Visio aún sombrea ligeramente su borde.
- Sigue abierto: el brillo que Visio añade en bordes curvos y en caras que reciben la luz, los colores de las
  luces, las esquinas a inglete, el material 8, las caras laterales con luces distintas de la predeterminada,
  un degradado a lo largo de los lados curvos, los sólidos que se atraviesan o comparten una cara (los
  miembros se ordenan enteros, no cara por cara), el contorno de la parte trasera, y el texto y las imágenes
  que convergen con la perspectiva. Para esto se necesita un renderizador 3D real o iluminación por píxel.

## Inventario de capacidades {#capability-inventory}

La paridad total con Microsoft Visio es un objetivo, no una afirmación actual. Instantánea: escrita por primera vez el 2026-10-09 y actualizada hasta el 2026-10-28 (Plantillas y llamadas 2026-10-15, Edición e historial 2026-10-28; Colaboración y comentarios reverificados el 2026-10-22). Las filas que no se nombran no se volvieron a comprobar después del 2026-10-09.

La fidelidad de los degradados sigue abierta: las capturas PNG nativas muestran que los colores de dos paradas
y los contornos que siguen el trazado difieren de la exportación SVG nativa. Las comparaciones exactas con SVG nativo
que aparecen más abajo no establecen paridad de trama nativa. Véase verification.md
para las capturas de trama de 68 casos y de 84 casos ampliadas y el
diagnóstico de trama de degradado no verificado.

La visualización de degradados lineales también cubre las formas de línea nativas de altura cero. Las capturas a lo largo de la línea,
perpendiculares y oblicuas rotadas cumplen los límites interiores existentes
en las seis rutas, tanto para SVG en vivo como portátil. Guardar/volver a analizar con el núcleo conserva su
pintura al mover directamente líneas rectas y mientras se mueve un control 2D no relacionado.
Las líneas rectas nativas horizontales, diagonales, verticales e invertidas ahora
se mueven por la ruta compartida de edición y dependencias con las fórmulas de punto medio y
longitud conservadas. Las seis rutas cubren controles, deshacer/rehacer, descarga y recarga.
Las líneas locales sin referencias también se eliminan mediante las comprobaciones compartidas de LockDelete y de referencias,
con eliminación nativa de cuatro líneas y comparaciones de historial/descarga/recarga de las seis rutas.
Las comprobaciones de movimiento incluyen bloqueos de extremos locales y heredados.
El redimensionado de la celda Width ahora admite Width positivo con Height cero en líneas
rectas locales demostradas. Las asignaciones nativas conservan las celdas de extremo y las fórmulas de
punto medio/ángulo mientras sustituyen Width y recalculan la geometría y los pins locales. Cuatro
orientaciones nativas y comparaciones de controles/historial/descarga/recarga de las seis rutas
verifican las cachés y las poses. Los interiores de degradado redimensionados cumplen los límites PNG nativos existentes
en las seis rutas en vivo/de exportación. Siguen abiertos: Height de línea distinto de cero,
fórmulas más amplias de redimensionado/movimiento 1D, enrutamiento/pegado, pintura de flechas,
trazos de tamaño en puntos y aceptación de reapertura en Office nativo.

La API compartida `move-line-endpoint` ahora edita las coordenadas de inicio o fin en líneas
rectas locales sin pegar demostradas, con fórmulas de transformación derivadas nativas. Ocho casos
nativos y doce escenarios de worker/historial/descarga/recarga de todos los frameworks verifican
las cachés y las poses. Los tiradores de extremo con puntero ahora confirman el mismo comando una sola vez al
soltar, con vista previa, cancelación y comparaciones nativas de pose/historial/guardado/recarga
de las seis rutas. Siguen abiertos los reemplazos estáticos de Width, los extremos invertidos o coincidentes, las fórmulas
más amplias y el enrutamiento de conectores pegados. El ajuste nativo de Visio y la manipulación de extremos
con el teclado siguen sin verificarse. Las proporciones nativas entre dibujo y página
0.5, 2 y 3 tienen 72 flujos distintos de API/puntero en seis frameworks,
con ambos extremos, deshacer/rehacer, descarga y recarga. Las mediciones SVG nativas independientes
verifican los tamaños físicos de papel y los extremos guardados, y los metadatos de escala de página se conservan
byte a byte. Otras escalas y convenciones de unidades siguen sin
verificarse. Las asignaciones nativas de extremos también verifican la pintura lineal oblicua del trazo
tras la edición por API, deshacer/rehacer y guardar/recargar: ocho casos de dos/tres paradas opacos y
translúcidos en seis frameworks, SVG en vivo y portátil. Los errores de interior
cumplen los límites existentes (máximo cuatro, media por debajo de 0.885), con píxeles exactos y
la aceptación de reapertura en Office nativo aún abiertos. Los mismos ocho casos de pintura también
pasan la edición real con puntero y la recarga guardada en los seis frameworks dentro de
los límites de pintura sin cambios y del contrato existente de geometría de puntero a cuatro decimales.
Otras direcciones/ángulos de degradado y los píxeles exactos de pintura con puntero siguen abiertos.

El comando compartido `create-line` crea líneas rectas sin pegar con transformaciones
derivadas de los extremos nativas, geometría local y valores de estilo por defecto de DocumentSettings.
El dibujo de líneas usa el ciclo de vida de gesto del rectángulo existente, la asignación compartida de ID de forma
y la conversión a página física; el menú y Ctrl+6 lo seleccionan. Cuatro
orientaciones nativas coinciden con las fórmulas, la geometría, los estilos y las poses en caché del núcleo.
Las seis rutas de framework verifican la creación real con arrastre, deshacer/rehacer, cancelación,
guardado público y recarga, con mediciones SVG nativas independientes de los extremos.
Las proporciones nativas entre dibujo y página 0.5, 1, 2 y 3 ahora tienen comparaciones de creación
en las seis rutas, incluidas las líneas que se extienden más allá del borde del papel. Los gestos
de línea conservan esos extremos en lugar de limitarlos a las dimensiones del papel.
El ajuste nativo con el ratón, la semántica y visibilidad de los gestos fuera de la página,
el pegado a líneas adyacentes, otros estilos de creación, otras escalas/convenciones de unidades,
los píxeles exactos de pintura y la aceptación de reapertura en Office nativo siguen sin verificarse.

Forma libre (Ctrl+5), Lápiz (Ctrl+4) y Arco (Ctrl+7) dibujan mediante un único comando compartido
`create-path`. El núcleo (`path-fit.ts`, `ui/draw-path-plan.ts`) ajusta el trazo del
puntero: Forma libre simplifica las muestras con Ramer-Douglas-Peucker y
ajusta segmentos cúbicos suaves a través de ellas; Lápiz divide el trazo en las esquinas
agudas en líneas rectas y arcos circulares; Arco dibuja un cuarto de la
elipse alineada con los ejes que abarca el arrastre. Un trazo de Forma libre o Lápiz que termina
a menos de 1/8 de pulgada de su inicio se cierra en una forma rellena; los trazados abiertos no
tienen relleno. Un trazo que se ajusta a un solo segmento recto se convierte en una línea ordinaria.
La forma es una forma 2D local cuya única sección Geometry usa solo filas
relativas (RelMoveTo, RelLineTo, RelCubBezTo, RelEllipticalArcTo; las proporciones de eje de los arcos son
la fórmula `Width/Height*k`), de modo que se mueve, gira, elimina, deshace y
redimensiona; la admisión de redimensionado acepta estas filas solo con esa prueba de proporción y
rotación de arco cero. No admitido o sin verificar: Visio escribe NURBSTo o
SplineStart/SplineKnot para las curvas de forma libre y ArcTo para los arcos de lápiz, que
no se reproducen; Lápiz encadena segmentos dentro de un mismo arrastre, no entre
arrastres separados, y no tiene modo de edición de vértices; Forma libre no tiene ajuste de
precisión; el ajuste nativo con el ratón no se infiere, y estas formas aún no se han
reabierto en Visio.

La herramienta Conector (Inicio > Herramientas > Conector, Ctrl+3) dibuja un conector
recto con `create-line` más `connect: { begin?, end? }`. Un extremo soltado
sobre una forma 2D visible, local y de nivel superior se pega a ella con pegado dinámico nativo
(de forma a forma): `_WALKGLUE(BegTrigger,EndTrigger,WalkPreference)` en las
celdas del extremo pegado, disparadores `_XFTRIGGER(Sheet.N!EventXFMod)`, `ObjType` 2, una
flecha final (código 4) y filas `Connect` (`FromCell` BeginX/EndX, `FromPart` 9/12,
`ToCell` PinX, `ToPart` 3). Un extremo soltado sobre el lienzo vacío queda sin pegar. La
forma bajo el puntero se resalta como destino de pegado mientras la herramienta está
activa. Los extremos pegados se sitúan en los puntos medios de los lados de los cuadros de alineación que están
más próximos entre sí (se omiten los pares coincidentes de formas que se tocan); mover,
redimensionar (incluido el redimensionado anclado), girar o voltear una forma pegada desplaza
y recalcula los extremos, el punto medio, la longitud y el ángulo del conector en la
misma transacción. Arrastrar un conector o uno de sus extremos despega los
extremos afectados, eliminar una forma pegada quita sus filas `Connect` y deja el
extremo del conector donde estaba, y eliminar un conector quita sus filas. Deshacer
y rehacer usan el historial de edición ordinario. Las páginas con pegado conservan las ediciones de formato, texto y
apilamiento.

Puntos de conexión y rutas. Inicio > Herramientas > Punto de conexión (Ctrl+Mayús+1)
agrega una fila `Connection` donde se hace clic en una forma 2D local de nivel superior, con
fórmulas `Width*x` y `Height*y` para que el punto siga el redimensionado
(`add-connection-point`); al hacer clic en un punto se selecciona y Suprimir lo quita
(`delete-connection-point`), despegando en su sitio los extremos pegados a él y renumerando
las filas posteriores junto con el pegado que las nombra. Vista > Ayudas visuales >
Puntos de conexión muestra los puntos de todas las formas (con las filas heredadas de la plantilla incluidas,
dibujadas más tenues) como marcadores x azules. Un extremo de conector soltado a menos de 8 píxeles de un
punto se pega a él con pegado de punto a punto: `PAR(PNT(Sheet.N!Connections.Xk,
Sheet.N!Connections.Yk))` en ambas celdas de extremo y una fila `Connect` con `ToCell`
`Connections.Xk` y `ToPart` 100 más el índice de fila (k cuenta las filas desde 1).
Soltar el extremo de un conector sobre una forma o un punto lo vuelve a pegar
(`glue-connector`). Los conectores nuevos son en ángulo recto por defecto: la forma de celdas del conector
dinámico de Visio (Angle 0, `Width` `EndX-BeginX`, `Height`
`EndY-BeginY`, `ShapeRouteStyle` 1, `ConLineRouteExt` 1) con una polilínea ortogonal
de un pequeño enrutador de candidatos que sale de cada extremo pegado por su
lado y evita cruzar las dos formas pegadas; la ruta se recalcula cuando una
forma pegada se mueve o se redimensiona, y la vista previa del movimiento la muestra en vivo. Diseño >
Conectores cambia los conectores seleccionados (y los nuevos) entre
Ángulo recto, Recto (`ShapeRouteStyle` 16, la forma de celdas recta) y Curvo
(`ConLineRouteExt` 2, un `NURBSTo` cúbico); Insertar > Conector elige el estilo
y activa la herramienta Conector. Todas ellas son ediciones ordinarias deshacibles.

Límites: el enrutador no es el de Visio (solo evita las formas colocables, véase la sección anterior al respecto;
sin espaciado entre conectores paralelos, sin Re-Layout); los conectores en ángulo recto y curvos
no se pueden redimensionar, girar ni voltear (cambian mediante sus extremos
y su ruta); los puntos de conexión se agregan y se pegan solo en formas 2D locales de nivel superior,
de modo que las instancias de plantilla (cuyos puntos proceden de la plantilla) no se pueden
pegar ni editar, y los puntos heredados solo se pueden mostrar; los puntos
nunca se agregan a formas 1D ni a grupos; las fórmulas distintas del pegado que leen las
celdas `Connections` de una forma impiden eliminar sus puntos; los valores de `ShapeRouteStyle` y
`ConLineRouteExt` siguen las constantes documentadas de Visio, pero no se ha verificado la
reapertura en el propio Visio de estos conectores, del pegado a puntos ni de la nomenclatura `Connections.Xk`;
el pegado en archivos guardados por Visio sigue rechazándose para las ediciones de
geometría porque sus conectores son instancias de plantilla; no se admite arrastrar un conector
junto con sus formas pegadas conservando el pegado. Vista > AutoConnect
se describe en su propia sección al principio.

La creación de rectángulos ahora comparte las referencias de estilo de DocumentSettings del comando de línea
y la admisión de estilos heredados. Los ID de estilo por defecto de línea/relleno/texto nativos estándar y personalizados distintos
verifican la geometría, el color, el grosor de línea y las poses efectivos del rectángulo. Las seis rutas de navegador comparan
los colores y la opacidad de relleno/trazo sin seleccionar con SVG nativo, y después verifican deshacer/rehacer y la recarga guardada.
Las fórmulas de estilo heredado que dependen de la forma siguen rechazándose. Otros estilos por defecto,
la pintura del texto, los píxeles exactos y la aceptación de reapertura en Office nativo siguen sin verificarse.

El comando compartido `create-ellipse` ahora usa la transformación de cuadro del rectángulo
y la construcción de estilo por defecto del dibujo. El menú Elipse y Ctrl+9 usan el mismo
ciclo de vida de gesto, la misma conversión de página y el mismo asignador de ID. Las fórmulas de control
DrawOval nativas se conservan, y las elipses locales canónicas alineadas con los ejes
pueden redimensionarse mediante el recalculador de dependencias existente. Las referencias de estilo estándar y personalizadas
verifican la creación/movimiento/redimensionado en el núcleo y la creación con puntero, los controles de geometría,
deshacer/rehacer y guardar/recargar públicos en las seis rutas. Las comparaciones nativas de extensión SVG y
color cubren las elipses básicas sin escalar. Las proporciones nativas entre dibujo y página
0.5, 2 y 3 también cubren la creación con puntero de rectángulos/elipses y el redimensionado/movimiento de elipses,
el historial y la recarga guardada en las seis rutas. Se reutiliza la conversión de página compartida,
y las partes de paquete no relacionadas permanecen sin cambios byte a byte. Los gestos de rectángulo y elipse
ahora conservan las coordenadas fuera del papel mediante la misma conversión sin límites
que las líneas, en lugar de colapsar ambas esquinas en el borde del papel. Los ejes de control arbitrarios,
otras fórmulas, otras escalas y la creación en navegador con rotación, el ajuste nativo, los píxeles exactos
y la aceptación de reapertura en Office nativo siguen sin verificarse.

El comando compartido `rotate-shape` también admite grupos 2D locales de nivel superior demostrados,
incluidos los descendientes anidados. Las asignaciones nativas del ángulo del padre verifican un
pivote personalizado a 30 grados y un grupo de dos niveles a 210 grados con una proporción
entre dibujo y página de 0.5. Las celdas y fórmulas locales de los hijos no cambian; el compositor
afín y el renderizador compartidos sitúan cada descendiente a partir de la transformación modificada del padre.
La admisión del modelo compartido ahora expone el tirador de puntero existente y el
menú de cuarto de vuelta a izquierda/derecha para esos árboles de grupo, junto con el control de ángulo.
Los giros conservan la admisión solo de hojas. Esto reutiliza la edición atómica de geometría existente,
la protección, las dependencias, el renderizador de vista previa, el worker y las rutas de historial. Siguen rechazándose las dependencias de descendientes afectadas por el Angle modificado, las plantillas,
los objetos externos, los descendientes 1D y el pegado. El ajuste nativo y la
semántica de selección de grupo, otras ediciones de grupo, los modos de visualización complejos, la pintura exacta
y la aceptación de reapertura en Visio nativo siguen abiertos.

El comando compartido `rotate-shape` fija el ángulo de una forma 2D local en radianes
mediante la transacción de geometría, la protección y la ruta de dependencias existentes.
El control experimental compartido acepta grados y reenvía ese comando.
Las rotaciones nativas de rectángulos y elipses a 30, -45, 90 y 210 grados, con
proporciones entre dibujo y página de 1, 2, 0.5 y 3, comparan las poses en caché y la
geometría y los estilos locales sin cambios. Los seis bindings cubren la edición con control, deshacer/rehacer y
guardar/recargar públicos. Se comprueban LockRotate local/heredado y las fórmulas de ángulo con guarda/dependientes;
las unidades de ángulo son explícitas. Las fórmulas de Angle estático resueltas y sin guarda
ahora comparten la prueba de dependencias/caché de origen del giro. Las capturas nativas de valor absoluto y
cuarto de vuelta verifican el reemplazo de fórmulas, incluida una asignación del valor actual
que cambia la fórmula sin cambiar la pose. Esa edición por API es
deshacible; los comandos con el mismo valor y sin fórmula siguen conservando los bytes de origen. Los flujos de control,
puntero y menú usan la misma ruta existente de comandos/historial.
Los tiradores de rotación con puntero reutilizan la
geometría compartida y conservan el pin de origen, incluidos los pivotes descentrados.
La vista previa en vivo usa el renderizador existente sin cambios en el origen ni en el historial;
el ajuste nativo y la pintura de la vista previa siguen sin verificarse. El constructor compartido de comandos de cuarto de vuelta
reutiliza la admisión de formas locales y la edición de rotación existente.
Diez comparaciones nativas por forma de 90 grados a izquierda/derecha cubren pins personalizados,
la normalización con signo, las páginas escaladas y ambos límites de media vuelta. El menú anidado
Posición > Girar formas ahora usa el control de menú anidado compartido y
enruta los comandos de 90 grados a izquierda/derecha por la ruta existente de worker/historial.
Voltear horizontalmente y Voltear verticalmente ahora usan una sola edición atómica del núcleo que alterna
la marca de giro local y niega Angle conservando el pin guardado. Cuatro comparaciones
nativas de rectángulo/elipse cubren un pivote personalizado a 30 grados y páginas escaladas
a 210 grados. Los giros horizontales nativos bloqueados y con ángulo protegido por guarda ahora
conservan la celda Angle original mientras alternan la marca de giro; ambas formas pasan las
comparaciones del núcleo y las comprobaciones de menú/historial/guardado/recarga de los seis bindings. Los bloqueos de
rotación heredados escalares también tienen cobertura de regresión en el núcleo. Las marcas FlipX/FlipY
protegidas por guarda ahora conservan su fórmula/caché mientras un Angle sin protección se niega, lo que coincide con
otras cuatro poses nativas de rectángulo/elipse. Los giros totalmente bloqueados conservan los bytes de origen
sin una parte sucia. Dos referencias nativas totalmente bloqueadas (Angle con guarda
más marca, y bloqueo de rotación más marca con guarda) ahora verifican poses y
bytes de origen sin cambios para rectángulo/elipse, incluidos los pivotes escalados/personalizados. Las comprobaciones de menú
de los seis bindings conservan la generación, el estado limpio y las ramas de deshacer/rehacer, e informan
de que no hubo ningún cambio. Las fórmulas de Angle/giro estáticas sin guarda ahora usan el
evaluador de dependencias de solo lectura compartido y la prueba de caché de origen. Tres capturas nativas
verifican las fórmulas de Angle distinto de cero reemplazadas y de marca alternada, y la conservación de una
fórmula de Angle cero; las comparaciones de menú/historial/guardado/recarga de los seis bindings cubren
estas poses de rectángulo/elipse. Siguen abiertos las fuentes dependientes desconocidas o incoherentes, las
transformaciones heredadas, los grupos/plantillas/pegado, los gestos de giro nativos más amplios y la
aceptación de reapertura en Microsoft Visio. Las protecciones no demostradas se rechazan
en lugar de sobrescribirse. Los comandos de rotación nativos con el teclado,
la rotación de formas agrupadas/de plantilla/pegadas y 1D, los casos más amplios de ángulo/fórmula
y de pintura de texto/degradado, los contornos/píxeles exactos y la aceptación de reapertura en Office nativo
siguen sin verificarse.

La asignación nativa de celdas de extremo tras una invalidación de Width conserva el Width fijo,
con cambio del punto medio y del ángulo mientras los extremos mostrados divergen de las celdas sin procesar.
Ocho casos nativos guardados verifican la geometría de visualización en seis frameworks, con
el rechazo actual del comando de extremo que conserva el modelo y los bytes de origen. La semántica nativa
de arrastre con el ratón para estos orígenes sigue sin verificarse; esto no es paridad de edición de
extremos tras el redimensionado de la celda Width.

Los rellenos lineales oblicuos guardados ahora usan el ayudante compartido de extremos físicos en lugar
de la rotación de cuadro del SVG nativo. La pintura nativa de rectángulo a 45 grados y la de 225 grados
en un rectángulo girado 30 grados cumplen los límites interiores existentes en
las seis rutas, para SVG en vivo y portátil, con un error máximo de canal de cuatro.
Otras formas/ángulos, contornos, píxeles exactos y la reapertura nativa siguen abiertos.

Los trazos lineales guardados ahora reutilizan el analizador, el muestreador y el pintor de degradados de relleno.
Los trazos nativos horizontales y verticales de rectángulo con dos/tres paradas y
transparencia independiente cumplen los límites de error de interior existentes en las seis
rutas, para el renderizado en vivo y el SVG portátil. Las capas de color los reemplazan con
pintura sólida de capa. Los trazos oblicuos de rectángulo a 45 grados y a 225 grados
en una forma girada 30 grados también cumplen esos límites de interior, con el
ayudante compartido de extremos físicos. Siguen abiertos los píxeles exactos, los contornos, otros ángulos/formas/grupos,
las puntas de flecha, las direcciones no lineales, los controles de edición y la aceptación de
guardar/reabrir nativa. Desde 2026-12-28 las líneas tienen también los degradados redondos y rectangulares
(`LineGradientDir` 1 a 13), sobre el contorno y la mitad del grosor de la línea a su alrededor, y un
degradado de relleno rectangular permanece vertical en una forma girada; `gradient-kinds-native.md` registra ambos y
lo que pinta Visio 16 para un degradado con una sola parada o ninguna. Las puntas de flecha tienen el degradado de su
línea (`line-gradient-arrows-native.md`).

Los rellenos opacos de dos paradas guardados ahora usan el perfil medido de sigma/gamma, y los rellenos
radiales guardados usan radios circulares físicos. La referencia de interior PNG nativa
sigue teniendo diferencias de canal distintas de cero; la transparencia y los píxeles exactos de borde
siguen abiertos. Esta mejora no establece paridad.

La referencia PNG nativa de degradados guardados ahora cubre los 68 casos capturados:
52 rectángulos (direcciones 0-12) y 16 rellenos de trazado (dirección 13 en rectángulos,
elipses, triángulos y polígonos con muescas), con dos/tres paradas y
pintura opaca/translúcida, en seis frameworks.
Las costuras internas entre regiones se suprimen en todos los rellenos de región. Los límites de exportación nativos
se registran de forma explícita; todos los degradados conservan una advertencia de fidelidad de trama.
Los rellenos de trazado reutilizan el contorno evaluado y el renderizador compartido de regiones/radial.
Los errores medidos de interior en rellenos de trazado siguen llegando a 10 niveles de canal, con
una media por debajo de 2.5. Siguen abiertos las curvas más allá de las elipses canónicas, los huecos, los contornos desplazados,
las topologías cóncavas más amplias y las comparaciones nativas transformadas.
La captura ampliada añade pentágonos, chevrones, formas en U y estrellas. Los 80
casos sin estrellas cumplen los límites de regresión existentes; los seis escenarios de estrellas
siguen siendo fallos de fidelidad esperados de forma explícita, con errores máximos de canal de 43.
Estos fallos se registran con independencia de las comprobaciones correctas de importación/renderizado.
Una captura aparte de 32 casos de trazado verifica la rotación de forma de 30 grados con las poses
nativas en el espacio de página. Veinticinco casos cumplen los límites de regresión existentes; las estrellas
y tres casos de polígonos opacos siguen siendo fallos explícitos. Los PNG girados se registran
con las extensiones de geometría nativas con un ajuste uniforme, en lugar del marco de
exportación SVG distinto. Siguen abiertos los píxeles exactos de contorno y las rotaciones/grupos más amplios.

El estado de implementación se basa en la inspección del código fuente. Los nombres de archivo de las pruebas identifican la evidencia; los recuentos actuales de pruebas superadas y las limitaciones se registran en verification.md. Los archivos de prueba generados y la escena de demostración original no establecen paridad visual con Microsoft Visio.

| Capacidad                                 | Objetivo                                                                                                                                                                                                                                                                              | Estado actual                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Evidencia a inspeccionar                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  | Aún falta                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| ----------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Admisión de paquetes VSDX                 | Lectura OPC/ZIP local segura                                                                                                                                                                                                                                                          | Implementación inicial                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Core package.ts; package.test.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          | Corpus más amplio de productores, revisión de seguridad independiente                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| Descubrimiento de formato y páginas       | Relaciones, orden de páginas, dimensiones                                                                                                                                                                                                                                             | Implementación inicial                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Core parser.ts; parser.test.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | Más documentos genuinos de prueba                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| Páginas de fondo                          | Resolver y dibujar páginas de fondo heredadas                                                                                                                                                                                                                                         | Parcial                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Core getVisioPageLayers; viewer render-svg.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Comparaciones con referencias de Visio; interacciones con la escala de página                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| Herencia de plantillas                    | Combinación de celdas/secciones de plantilla e instancia                                                                                                                                                                                                                              | Parcial                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Core shapes.ts y sheet.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 | Redimensionado dirigido por fórmulas, semántica completa de plantillas                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| Transformaciones de grupo                 | Sistemas de coordenadas anidados, rotación, giros y modos de visualización de grupo                                                                                                                                                                                                   | Parcial                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Core geometry.ts; groupDisplayMode; pruebas de orden del renderizador                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | Corpus de grupos complejos y renders de referencia                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| Trazados básicos                          | Segmentos de mover, línea y cuadráticos/cúbicos relativos                                                                                                                                                                                                                             | Parcial                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Core geometryPaths en geometry.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | Corpus exhaustivo de conformidad de geometría                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| Elipses y arcos                           | Geometría nativa en caché de arcos y elipses                                                                                                                                                                                                                                          | Parcial                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Core geometry.ts; geometry.test.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | Casos degenerados e imágenes de referencia                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| NURBS, splines, polilíneas                | Todas las formas de fila Geometry de Visio                                                                                                                                                                                                                                            | Parcial: polilíneas, splines en caché y aproximación NURBS acotada                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | Core geometry.ts; pruebas analíticas literales/de spline; fixture NURBS real de origen externo                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | Formas periódicas/no sujetas, expresiones, límites de error globales y fixtures de splines nativos                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| Estilos de línea y relleno                | Estilos completos, patrones, degradados y opacidad                                                                                                                                                                                                                                    | Parcial: remates/guiones en caché, degradados de tema y degradados lineales, radiales y rectangulares guardados que giran con la forma, patrones ortogonales clásicos nativos 25-30, patrones de región triangular 31-35 y patrones radiales 36-40; mosaicos de trama nativos 2-24 con alfa de primer plano/fondo separados; ejes de trama alineados con la página, fase nativa de cuarto de vuelta y bordes nítidos; patrones de línea y relleno desde maestros                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          | Core style/root y pruebas de degradado horizontal generado; diez degradados de tema reales; seis trazos reales del patrón 23; pruebas de pintura SVG; pruebas de pintura de capa y de degradado de relleno heredado; degradados clásicos nativos de dos y tres paradas; 46 páginas nativas de patrones, pruebas exactas de mosaico RGBA y comparaciones de interior en vivo/exportadas de las seis rutas; 23 páginas nativas de cuarto de vuelta y 23 escaladas; 46 páginas nativas de una sola forma con giro X/Y y 92 páginas de grupos de dos niveles con cuarto de vuelta/reflejados con comparaciones exactas de interior en vivo/exportadas de las seis rutas; regresiones de afín compartida y de transformación de trama; diez páginas nativas de degradado radial opaco/translúcido y diez páginas de degradado de región con 240 comparaciones exactas de página completa en vivo/exportadas; degradados nativos guardados de 90/270 grados con marcadores de posición de tema heredados; comparaciones históricas nativas SVG de 30 grados opaco y 225 grados translúcido, reemplazadas por la proyección física PNG nativa para los rellenos oblicuos guardados; siete ajustes preestablecidos radiales modernos y cinco rectangulares modernos con comparaciones nativas opacas/translúcidas | Igualdad de píxeles en tramas oblicuas (quedan diferencias de un byte por canal), transformaciones de grupo anidadas más amplias, redimensionado y colocación de giros oblicuos, degradados de región agrupados/girados más amplios, degradados guardados transformados más amplios, rellenos y efectos que siguen el trazado y edición/guardado/reapertura nativos                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| Puntas de flecha                          | Todas las variantes de extremo de conector                                                                                                                                                                                                                                            | Parcial: códigos 1-7 y 9; geometría abierta nativa y códigos rellenos rectos 2, 4, 5, 6 con normalización medida de escala de página/dibujo; los glifos conservan su tamaño en líneas cortas, cerradas y de varias filas, y las secciones que se pueden rellenar no tienen ninguno; extremos de línea desde maestros                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | Viewer arrowheads.ts; marcadores SVG                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | Dirección de los extremos solapados en arcos cortos, códigos restantes, corpus más amplio de páginas escaladas y corpus de píxeles en navegador                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| Conectores y pegado                       | Conectividad, enrutamiento, pegado dinámico                                                                                                                                                                                                                                           | Parcial: modelo de lectura; la herramienta Conector crea conectores en ángulo recto (por defecto), rectos o curvos con pegado nativo de forma a forma o de punto a punto que siguen a las formas movidas, redimensionadas, giradas o eliminadas; la herramienta Punto de conexión agrega y elimina puntos; los extremos se vuelven a pegar                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | Modelo de conexión de página del núcleo; edit-connector*.ts, edit-connection-points.ts, connector-route.ts y sus pruebas; viewer-connector-tool.ts, viewer-connection-points.ts, viewer-connector-routes.ts y sus pruebas; connectors.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Paridad con el enrutador de Visio (evitación de obstáculos, saltos de línea, Re-Layout), pegado en grupos/plantillas, ediciones de pegado guardadas por Visio, reapertura nativa                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| Fórmulas de ShapeSheet                    | Recálculo y dependencias                                                                                                                                                                                                                                                              | Parcial: recálculo numérico acotado de dependencias para ediciones de geometría admitidas y cachés numéricas locales de número/recuento de páginas en las ediciones de página                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Pruebas del núcleo de fórmulas, edit-recalculate y de revisión independiente                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              | Grafo acotado de paquete/plantilla/tema, funciones dinámicas y conformidad nativa                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| Texto                                     | Ejecuciones, márgenes, orientación, párrafos y disposición                                                                                                                                                                                                                            | Parcial: ejecuciones enriquecidas, ajuste de línea, espaciado, RTL y viñetas; alfa del color de carácter cuantizado a bytes                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | Modelo de párrafo del núcleo; pruebas acotadas de disposición de texto/párrafo; transparencia de carácter nativa y regresiones compartidas de SVG/instantánea                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Métricas exactas de fuentes de Visio, tabulaciones, tipografía avanzada y comparaciones con referencias                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| Temas y estilos                           | Colores de tema, variantes y herencia                                                                                                                                                                                                                                                 | Parcial: registros de tema seleccionados, cachés de estilo raíz explícitas, ediciones de Estilos rápidos que se resuelven a partir de ellas, y temas y variantes integrados por página (pestaña Diseño)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Resolvedor de temas del núcleo; colores/degradados de origen externo; regresiones de caché raíz con hash fijado                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | Cachés ausentes, variantes/fuentes/efectos de tema completos y equivalencia con referencia nativa                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| Imágenes y datos externos                 | Objetos de trama, vectoriales, OLE y externos                                                                                                                                                                                                                                         | Parcial: se insertan y renderizan PNG/JPEG/GIF, BMP, TIFF, SVG estático y EMF clásico acotado, recortados a la sección Geometry que indica ClippingPath                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Ciclos de ida y vuelta del núcleo, inserción de imágenes en navegador, corpus de seguridad y sondas BMP/TIFF/EMF de Visio 16.0                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | Registros EMF no admitidos, EMF+/WMF, OLE, reapertura SVG nativa y variantes de trama sin probar                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| Capas                                     | Visibilidad, bloqueos, colores y ajustes de impresión                                                                                                                                                                                                                                 | Parcial: controles de visualización compartidos, visibilidad acotada (una forma se muestra mientras se muestre alguna de sus capas; las marcas de impresión se aplican al papel, al PDF y al PNG como en Visio), colores y transparencia de capa tal como los pinta Visio 16                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              | Core layer-paint.test.ts y layer-paint-native.test.ts; pruebas de renderizado e instantáneas compartidas; API de los seis bindings                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | Cambiar el color de una capa; reapertura nativa del nuevo corpus de pintura                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| Datos de forma e hipervínculos            | Propiedades, gráficos de datos y vínculos                                                                                                                                                                                                                                             | Parcial: datos en caché, metadatos de hipervínculo con guarda, edición local de Vínculo y ScreenTip con seguimiento mediante Ctrl+clic; Definir datos de forma (agregar, cambiar y eliminar filas Property tipadas: cadena, número, booleano, fecha, listas fijas y variables, en formas locales e instancias de plantilla de nivel superior); Datos > Importación rápida e Importación personalizada de un CSV o libro local (primera hoja o la elegida, rango opcional, fila de encabezado) mediante el cargador xlsx compartido, guardado como partes DataRecordSets (recordsets.xml, partes de datos de conjunto de filas ADO, relaciones y tipos de contenido) con vínculos RowMap; la ventana Datos externos con arrastrar para vincular, Vincular a formas seleccionadas, Vincular automáticamente por una columna clave que coincide con el texto o el nombre de la forma, Desvincular y Quitar; Actualizar todo mediante la columna de identificador único (orden de filas cuando no se eligió ninguna), con informe de las formas cuya fila desapareció, mediante un identificador de File System Access cuando el navegador lo proporciona y, en caso contrario, eligiendo de nuevo el archivo; Gráficos de datos como formas simples y formato: los textos de llamada, las barras de datos y los círculos de iconos son formas marcadas independientes, Posición, Configurar y Espaciado automático vuelven a dibujar los gráficos generados a partir del campo, la posición y el rango que recuerdan, Color por valor cambia el relleno de la forma y recuerda el anterior, Quitar gráficos de datos y una leyenda vertical agrupada                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | Pruebas de ida y vuelta del núcleo de datos de forma y de conjuntos de datos (edit-shape-data.test.ts, edit-data.test.ts, data-table.test.ts, data-graphics.test.ts); viewer-data.test.ts; data.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Subdirecciones externas, marcos, vínculos en instancias de plantilla; eliminación de filas de datos de forma heredadas de la plantilla; las filas que leen las fórmulas se rechazan; la conexión de datos guardada nombra el archivo de origen pero no su carpeta, de modo que Visio no puede actualizar el origen por sí mismo, y la aceptación por Microsoft Visio de los DataRecordSets y la conexión escritos no está verificada; Vincular datos abre la ventana Datos externos en lugar del asistente selector de datos de Visio; la salida de Data Visualizer no está verificada con Visio y los Campos de gráfico de datos y los Gráficos de datos avanzados solo editan los gráficos marcados de este visor; no se escriben las plantillas de gráfico de datos de Visio (llamadas, barras de datos y conjuntos de iconos que siguen a su forma), de modo que los gráficos del visor no se mueven con la forma y no se actualizan al refrescar hasta que se aplican de nuevo; leyendas horizontales; los tipos de duración y moneda son de solo lectura |
| Stencils y llamadas                       | Más formas, Formas rápidas, archivos de stencil y llamadas                                                                                                                                                                                                                            | Parcial. Más formas abre stencils integrados con ShapeSheets originales (Formas básicas de diagrama de flujo y Formas de flecha, `stencils.ts` y `stencil-shapes.ts`); cada uno se abre como una sección plegable y cerrable de la ventana Formas, se puede buscar desde Buscar y se coloca por la misma ruta de inserción y con el mismo Estilo rápido por defecto que las Formas básicas. Formas rápidas muestra las primeras plantillas de cada stencil abierto, editable con Agregar a / Quitar de Formas rápidas; los stencils abiertos y las Formas rápidas persisten por navegador en localStorage. Insertar > Llamada (Rectángulo, Redondeado, Óvalo, Solo texto) agrega un cuadro de texto User.msvStructureType = "Callout" y un conector de guía recto pegado a él y a la forma seleccionada con el pegado dinámico del núcleo, de modo que la guía sigue a cualquiera de las dos formas; eliminar la llamada elimina su guía                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  | stencils.ts, stencil-shapes.ts, stencil-catalog.ts, shapes-sections.ts, edit-diagram-parts.ts; stencils.test.ts, shapes-sections.test.ts, viewer-diagram-parts.test.ts, diagram-parts.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Stencils binarios heredados (.vss; los archivos .vssx, .vstx y .vsdx se leen); comportamientos nativos completos de plantillas, edición visual y de texto enriquecido de plantillas, y persistencia automática de Mis formas; algunas curvas son polilíneas; la guía de la llamada es un conector separado, no parte de una plantilla de llamada, y no se escriben las fórmulas Relationships DEPENDSON(3/6); no se ha reabierto en Visio                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| Contenedores y calles                     | Relaciones de contenedor y disposición                                                                                                                                                                                                                                                | Parcial. Insertar > Contenedor (Clásico, Sencillo, Banner, Discontinuo) y el menú de forma Contenedor envuelven las formas de nivel superior seleccionadas (o agregan uno vacío) en una sola edición deshacible `insert-container` del núcleo: una hoja 2D local con User.msvStructureType = "Container", una banda de encabezado y un margen alrededor de los miembros, situada detrás de ellos. Arrastrar el contenedor mueve a sus miembros en la misma transacción; eliminarlo los conserva. La pertenencia se escribe en la forma de Visio: la celda Relationships del contenedor es SUM(DEPENDSON(1, Sheet.N!SheetRef(), ...)), cada miembro lleva DEPENDSON(4, Sheet.C!SheetRef()) de vuelta, y las filas User msvStructureType, msvSDContainerMargin y msvSDContainerResize (más el propio ooxmlContainerHeading del editor) guardan el comportamiento; la fila privada anterior ooxmlContainerMembers aún se lee. Una forma soltada o movida por completo dentro de un contenedor se une al más interno, un miembro cuyo centro lo abandona se quita, y el contenedor crece para ajustarse a sus miembros con su margen (msvSDContainerResize 1 crece, 2 se ajusta con precisión, 0 lo deja igual) en la misma transacción deshacible (ediciones `reconcile-containers` y `set-container-members` del núcleo); eliminar un miembro o un contenedor poda los vínculos                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | edit-diagram-parts.ts, shape-structure.ts, ui/diagram-parts.ts, viewer-diagram-parts.ts; edit-diagram-parts.test.ts, ui/diagram-parts.test.ts, viewer-diagram-parts.test.ts, diagram-parts.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | Los tipos DEPENDSON (corregidos el 2026-10-30 a 1 en el contenedor, 4 en un miembro, confirmados mediante COM) y los valores de redimensionado, la banda de encabezado escala con el marco en lugar de conservar su altura, solo se redimensionan los contenedores ordinarios sin rotación, redimensionar el propio contenedor no cambia la pertenencia, listas y calles, fórmulas de contenedor; 2026-10-29: un contenedor insertado por el núcleo (y uno vacío) se abrió en Visio 16.0 compilación 20527 sin reparación y la geometría de su marco coincidió con nuestras celdas en caché (203 celdas, delta máximo 0) y sobrevivió a Guardar como y reabrir en Visio; no se comprobó si Visio lo reconoce como contenedor (la pertenencia es la fila User no nativa) ni el comportamiento de contenedor, como mover miembros, véanse las [comprobaciones nativas de la familia de ediciones](/verification#native-visio-edit-family-checks-2026-10-29)                                                                                                      |
| Búsqueda de texto del documento           | Buscar y navegar por el texto coincidente del diagrama                                                                                                                                                                                                                                | Parcial: búsqueda literal acotada en las formas visibles de todas las páginas                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             | Pruebas compartidas de controlador/índice/UI e integración nativa de los seis bindings                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Resaltado por ocurrencia, expresiones regulares, intercalación por idioma, búsqueda en datos de forma y comparación de visibilidad nativa                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| Navegación de páginas                     | Pestañas de página inferiores de Visio, Ctrl+Re Pág/Av Pág y estado "Página N de M"                                                                                                                                                                                                   | Parcial: pestañas de página compartidas, inserción de páginas en blanco y los diálogos Reordenar páginas, Cambiar nombre de página y Eliminar página con deshacer/rehacer                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 | Pruebas del núcleo edit-pages, edit-page-order, edit-page-rename, edit-page-delete y edit-page-formulas; page-insertion.test.ts de la UI compartida; page-insertion.spec.ts de navegador de los seis bindings; scripts de reapertura nativa en Visio                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | Opción de renumerar al eliminar y valores por defecto de reemplazo de plantilla/configuración regional; fórmulas de página generales heredadas/de cadena/de contexto de renderizado de fondo; corpus más amplio de ajustes de página nativos                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| Configuración de página y fondos          | Diseño > Configuración de página, Fondos, Bordes y títulos y Vista > Saltos de página                                                                                                                                                                                                 | Parcial: orientación, tamaños estándar, Ajustar al dibujo, crecimiento de Tamaño automático hacia la derecha y arriba, diálogo Configuración de página (papel, tamaño, escala de dibujo, propiedades de página), fondos VBackground, bordes y títulos de texto sin formato, líneas de salto de página                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | Core edit-page-setup.test.ts, edit-page-decoration.test.ts; viewer-page-setup.test.ts de la UI; page-setup.spec.ts de navegador                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | Reapertura nativa, plantillas de fondo y títulos PAGENAME de Visio, crecimiento de Tamaño automático hacia la izquierda/abajo, edición de márgenes y del zoom de impresión, origen de mosaico de Visio                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| Zoom y ajuste                             | Control deslizante de zoom de la barra de estado de Visio, Ajustar a la ventana (Ctrl+Mayús+W), Ancho de página, 100%, Ctrl+rueda                                                                                                                                                     | Implementación inicial: control deslizante de zoom compartido de ooxml-ui, grupo Zoom de la cinta Vista y la ventana flotante Panorámica y zoom (miniatura de página, contorno del área visible, clic o arrastre para desplazarse, teclas de flecha, zoom con Ctrl+rueda, y su propio control deslizante de zoom del 10% al 800%, sincronizado con el dibujo y la barra de estado), además del tacto: zoom con pellizco de dos dedos alrededor del punto medio con desplazamiento de dos dedos (mín. 10%, máx. 800%), desplazamiento con un dedo sobre el papel vacío, toque para seleccionar, pulsación larga y soltar para el menú contextual de la forma, un radio de acierto de dedo mayor para conectores y líneas finos, tiradores más grandes con un puntero grueso y touch-action none en la ventana de dibujo (viewer-touch-gestures.ts, viewer-touch-math.ts, viewer-touch-hit.ts)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              | viewer-element.ts; viewer-commands.ts; viewer-pan-zoom.ts; viewer-chrome.test.ts; viewer-pan-zoom.test.ts; visio-toolbar.spec.ts; task-windows.spec.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Valores preestablecidos del diálogo Zoom, redimensionar el contorno de Panorámica y zoom para hacer zoom, pellizco sobre la miniatura de Panorámica y zoom, las flechas de autoconexión táctiles, los gestos de deslizamiento y el rendimiento con diagramas grandes                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           |
| Comandos de cinta y barra de herramientas | Ventana de Microsoft Visio: backstage Archivo, Barra de herramientas de acceso rápido, pestañas Inicio, Insertar, Diseño, Datos, Proceso, Revisar, Vista y Ayuda, Tell me, ventana Formas, menús contextuales, barra de páginas y barra de estado, con los métodos abreviados nativos | Parcial. La disposición sigue una captura de Visio 16: pestañas, grupos, comandos grandes y de tres filas, menús desplegables y divididos, iniciadores de diálogo; backstage Archivo; Tell me what you want to do (Alt+Q) sobre cada comando de la cinta con su ubicación; KeyTips (Alt y luego letras) en las pestañas y en ambos niveles de Inicio y Vista; la ventana Formas con el stencil Formas básicas y una tira Formas minimizada que la reabre; menús contextuales de formas y páginas; pestañas de página con Todas las páginas e Insertar página; el botón Modo Presentación en la barra de estado. Funcionan: formato acotado de Inicio y de ejecuciones mixtas, la galería de Estilos rápidos y los ajustes preestablecidos de Efectos > Sombra, Copiar formato (relleno, línea y texto; sin degradados ni efectos) y Cambiar mayúsculas y minúsculas, duplicado de origen y portapapeles de formas del visor, orden de formas, selección múltiple, eliminación atómica y alineación/distribución (véase más arriba), Deshacer/Rehacer, Herramienta Puntero con movimiento de selección 2D local y marco de selección, herramienta Conector (Ctrl+3, conectores en ángulo recto, rectos o curvos con pegado de forma a forma o de punto), herramienta Punto de conexión (Ctrl+Mayús+1), Vista > Puntos de conexión, Diseño > Conectores e Insertar > Conector, las herramientas de dibujo Rectángulo, Elipse, Línea, Forma libre, Arco y Lápiz, Herramienta Texto de tamaño fijo y cada plantilla de Formas básicas (Elipse y Círculo como elipses nativas, el resto como contornos de línea locales de `basic-shapes.ts`; las curvas de la Lata son polilíneas y los ShapeSheets de plantilla propios de Visio no se reproducen), Cambiar forma (la galería Inicio > Edición de las Formas básicas, habilitada para exactamente una forma 2D local de nivel superior: sus secciones Geometry se reemplazan mediante la edición `change-shape` del núcleo, conservando posición, tamaño, rotación, giros, texto y formato, con Rounding fijado para el rectángulo redondeado y borrado en los demás casos; Elipse y Círculo usan la fila Ellipse nativa y conservan el tamaño propio de la forma; las instancias de plantilla, los grupos, las líneas y conectores 1D, las imágenes, las formas pegadas, las formas con tiradores de control, LockReplace o LockVtxEdit y los contornos que leen otras fórmulas se rechazan con su motivo; no se reproduce el reemplazo de plantilla propio de Visio, que intercambia la plantilla y su ShapeSheet, y las formas cambiadas aún no se han reabierto en Visio), Insertar cuadro de texto y Página en blanco, Editar texto, Datos de forma, Buscar, Propiedades de capa, Regla, Cuadrícula, Paneles de tareas, Panorámica y zoom, preajustes de zoom, Ajustar a la ventana, Ancho de página, Modo Presentación (F5, presentación de solo lectura página por página), Pantalla completa, Archivo Nuevo dibujo en blanco, Abrir, Guardar y Guardar como (copia VSDX), Exportar SVG, Imprimir la página actual, Cerrar, Información, Cuenta (editor de perfil compartido de ooxml-ui, almacenado en este dispositivo) y Opciones de Visio (diálogo de opciones compartido de ooxml-ui; se respetan Nombre de usuario e Iniciales, el resto de ajustes están deshabilitados con su motivo). Todos los demás comandos, plantillas y páginas son visibles, están deshabilitados y nombran la capacidad ausente. Compuesto a partir de elementos compartidos de ooxml-ui, incluidos la fila de pestañas de la cinta, el backstage Archivo, la vista previa de impresión, la barra Buscar y las reglas | ribbon*.ts, backstage.ts, viewer-backstage.ts, viewer-options.ts, viewer-tell-me.ts, viewer-options.test.ts, shapes-window.ts, viewer-stencil.ts, ribbon-change-shape.ts, viewer-change-shape.ts, edit-change-shape.ts, viewer-context-menu.ts, viewer-commands.ts, viewer-presentation.ts, viewer-ruler.ts; viewer-chrome.test.ts, viewer-commands.test.ts, viewer-presentation.test.ts, shapes-window.test.ts, viewer-change-shape.test.ts, edit-change-shape.test.ts, visio-toolbar.spec.ts. Creación y eliminación de un rectángulo reabiertas en Visio 16 mediante COM con PinX/PinY/Width/Height exactos; las demás plantillas de Formas básicas aún no se han reabierto en Visio                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Interoperabilidad nativa con el portapapeles y admisión más amplia del portapapeles, formato de texto avanzado, fuentes y efectos de tema, efectos de bisel y 3D, agrupación y admisión de disposición más amplia, Cambiar forma para instancias de plantilla y los comandos restantes de Insertar, Diseño, Proceso y Revisar necesitan nuevos comandos de edición del núcleo. También faltan: exportación a PDF vectorial o con texto seleccionable (la exportación a PDF son páginas de imagen), Ayuda incluida, admisión más amplia de gestos sobre el lienzo y edición visual de plantillas. Saltos de página funciona                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| Selección de formas                       | Identificar formas por página e ID de forma                                                                                                                                                                                                                                           | Selección múltiple ordenada e inmutable, alternancias aditivas con puntero/teclado, Seleccionar todo, Escape y primera seleccionada como principal; los seis bindings nativos de estado/eventos                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | Selección con ámbito de página, foco móvil, pruebas de ciclo de vida y flujos de formato/disposición en navegador de los seis bindings                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Selección con marco, auditoría de tecnologías de asistencia y de navegadores más amplia                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| Integración con frameworks                | Un solo renderizador en todos los frameworks anfitriones                                                                                                                                                                                                                              | Seis adaptadores nativos delgados con pruebas de ciclo de vida                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | Comprobaciones en tiempo de ejecución de React/Vue/Angular/Svelte/Solid/vanilla; comprobaciones seleccionadas de SSR/hidratación                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          | Empaquetado independiente, matriz de navegadores y de versiones históricas de dependencias pares                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| Edición e historial                       | Mover, redimensionar, estilo, texto, deshacer/rehacer                                                                                                                                                                                                                                 | Texto sin formato experimental y creación/movimiento/redimensionado/eliminación 2D locales de nivel superior admitidos (creación de rectángulos y elipses canónicas), creación/movimiento de líneas rectas locales sin pegar, redimensionado de la celda Width y ediciones de extremo por API/puntero, eliminación de líneas locales sin referencias, además de comandos de rotación/cuarto de vuelta/giro locales (incluidas fórmulas de transformación estáticas demostradas), movimientos acotados de instancias de plantilla primitivas con pins locales explícitos, formato local acotado y orden de apilamiento, alineación/distribución con selección múltiple, redimensionado con selección múltiple, redimensionado de grupos locales planos (ocho tiradores, ResizeMode 0-2) y eliminación atómica con deshacer/rehacer                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         | Controles de geometría compartidos, API atómica, reenvío a los seis bindings y pruebas de edición en Chrome; corpus del núcleo: 12 instancias de plantilla admitidas en cuatro archivos, 59 rechazos de 71 analizadas                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     | Visio 16.0 nativo, 2026-10-29: 23 casos de edición superados (más 3 rechazos deliberados del núcleo) en el documento de referencia completo creado por Visio y 22 en el plano se abren sin reparación, se leen iguales y se recalculan iguales (movimiento, redimensionado, formato y disposición de instancias de plantilla; movimiento y redimensionado de formas pegadas con seguimiento del conector; duplicado y eliminación de líneas pegadas; geometría, grupo, selección múltiple, contenedor). La eliminación de plantillas, las ediciones de grupo más allá de rotación y redimensionado, los diseños de conector fuera del subconjunto de pegado dinámico registrado, las dependencias de paquete no admitidas, el texto enriquecido y la fidelidad de píxeles siguen sin admitirse o sin verificarse                                                                                                                                                                                                                                               |
| Guardado nativo e ida y vuelta            | Guardar VSDX editable conservando las partes desconocidas                                                                                                                                                                                                                             | Exportación experimental de una copia VSDX local para las ediciones admitidas de texto, geometría, formato y orden                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | Pruebas del núcleo de conservación atómica, dependencias y seguridad independiente; ediciones aisladas en worker, historial acotado y copias descargadas explícitas. Los paquetes firmados y con macros se rechazan                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | Escritor general, texto enriquecido y fidelidad nativa general; reapertura, recálculo de fórmulas y guardado como copia en Visio 16.0 nativo superados para las familias de edición registradas el 2026-10-29 (registro de verificación); eliminar congela las celdas que leen una forma eliminada como Visio (native-delete-*.json)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           |
| Exportación e impresión                   | SVG, imágenes, PDF y disposición de impresión                                                                                                                                                                                                                                         | Parcial: exportación SVG, Archivo > Imprimir de la página actual como una sola hoja (sin división en páginas de impresión ni ajustes de impresora guardados) y artefactos de impresión inmutables acotados                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | API compartidas de exportación/instantánea, pruebas de handle de los seis bindings, instantánea real de cuatro páginas y pruebas de píxeles de trama                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | Marcos/diálogos de impresión, ajustes guardados de impresora/capas, salida PNG/PDF, fuentes incrustadas y comparación nativa                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| Formatos Visio heredados y otros          | VSD, VDX, stencils, plantillas, macros                                                                                                                                                                                                                                                | Vista previa binaria VSD v11 acotada mediante ole2                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | Despacho por firma de bytes; transformaciones explícitas de página/forma, geometría de movimiento/línea y texto sin formato con estilos alternativos diagnosticados. Se conserva el origen heredado, con la edición/exportación VSDX deshabilitada.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | Versiones binarias anteriores, grupos/plantillas, formato enriquecido, geometría compleja, fidelidad nativa de Visio, VDX, stencils, plantillas y macros                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| Colaboración y comentarios                | Edición compartida con estado duradero                                                                                                                                                                                                                                                | Parcial: Archivo > Compartir inicia una sesión en vivo (ooxml-core/collab, Yjs) entre ventanas de este navegador mediante BroadcastChannel, y un anfitrión define la propiedad `collaboration` para compartir entre dispositivos mediante su propio servidor y-websocket, proveedor, sesión Yjs o WebRTC. Las páginas, formas (hasta celdas, filas y secciones), conectores, plantillas e imágenes se combinan elemento por elemento (`ooxml-core/visio/collab`); las demás partes del paquete se comparten enteras, con la última escritura por parte prevaleciendo. Deshacer y rehacer actúan solo sobre las ediciones de esta ventana. Existen cursores y selecciones en vivo, `authToken` y reescritura del propietario (`onWriteBack`); los colaboradores se muestran con el elemento de presencia compartido de ooxml-ui                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | core collab/mapping.test.ts y collab/session.test.ts; viewer-share.test.ts, viewer-collaboration.test.ts, viewer-presence.test.ts; viewer-write-back.ts                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   | Un servidor alojado (traiga el suyo), combinación dentro de una misma forma (dos ediciones de una celda conservan un solo valor), análisis incremental de los cambios remotos, comentarios con hilos y en vivo (los comentarios se guardan en el archivo; véase más arriba), roles más allá de los consultivos (un servidor debe aplicarlos). Véase collaboration.md                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           |
| Paridad visual con Visio                  | Equivalencia medida en documentos reales                                                                                                                                                                                                                                              | No establecida; corpus real en comparación                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                | Se importan 19 dibujos de origen externo; las comparaciones secundarias con miniaturas incrustadas revelan diferencias                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Renders de referencia completos, fuentes/ajustes, fidelidad medida y revisión manual                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           |
| Redondeo de esquinas                      | Geometría contigua redondeada                                                                                                                                                                                                                                                         | Parcial: líneas rectas en cualquier ángulo, abiertas o cerradas, con los radios de Visio                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  | 31 contornos grabados en Visio 16 (`corner-rounding-native.test.ts`); regresiones analíticas; cinco rectángulos 60973 y siete conectores (18 esquinas en caché)                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                           | PolylineTo comprimido y redondeo de trazados mixtos/curvos; reenrutamiento en vivo y comparación visual nativa más amplia                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| Escalas de dibujo/página                  | Unidades físicas nativas de página y dibujo                                                                                                                                                                                                                                           | Parcial: geometría de página y de formas normalizada; la inserción con puntero vuelve a convertir a pulgadas de dibujo                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    | Core page-scale.test.ts; page-scale.test.ts de la UI; seis páginas nativas de Visio                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | Corpus nativo más amplio de grupos/imágenes/fondos; cierre de dependencias de edición nativa; píxeles de navegador                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |

## Evidencia requerida {#evidence-required}

1. Documentos genuinos creados con Visio y un corpus representativo de compatibilidad.
2. Renders de referencia de Visio con versión, con fuentes y ajustes de página.
3. Comparaciones medidas de geometría, texto, conectores y estilos.
4. Pruebas de edición, guardado y reapertura de extremo a extremo en Microsoft Visio.
5. Conservación de partes XML y relaciones desconocidas.
6. Pruebas de interacción y accesibilidad entre frameworks y navegadores.

Las advertencias son útiles pero no exhaustivas. La ausencia de diagnósticos no es una garantía de fidelidad.

## Referencias {#references}

- [Referencia del formato de archivo de Microsoft](https://learn.microsoft.com/en-us/office/client-developer/visio/visio-file-format-reference)
- [Introducción a VSDX](https://learn.microsoft.com/en-us/office/client-developer/visio/introduction-to-the-visio-file-formatvsdx)
- [MS-VSDX](https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/50c23601-c943-4ff2-b4a1-02445f52daf0)
- [Motor](https://github.com/ChristopherVR/ooxml), implementado en este repositorio en `src/core/visio` (la UI del visor está en `src/ui/src/visio`).

## Gráficos creados como instancias de plantilla, 2026-10-31 {#created-charts-as-master-instances-2026-10-31}

- **Instancias de las plantillas ocultas de Visio.** `create-swimlanes` (los iniciales de Archivo > Nuevo y los comandos
  Insertar calle) ahora agrega CFF Container, Swimlane List, Phase List, Swimlane y Separator al
  dibujo (ocultos, `MasterType` 34, `cff-author.ts`) y toda edición que toque una
  página multifuncional estampa el marco, las listas, las calles y los separadores con esas plantillas
  (`edit-swimlane-stamp.ts`), incluidas las calles y los separadores que se inserten después. La página se relaciona
  con cada plantilla que usa.
- **Por qué importa la relación de la página.** Descubierto con Visio 16 mediante COM: una instancia de una plantilla
  con la que la página no tiene relación se descarta en silencio cuando Visio carga la página (todo el gráfico
  desapareció). Se aisló sobre quince variantes de la parte de plantillas, la entrada, los ID, los nombres y las celdas
  de instancia; solo importó la relación de la página. `edit-master-instance.ts` ya hacía esto para
  las colocaciones de stencil.
- **Verificado con Visio 16 (COM, solo lectura).** Ambos iniciales se abren sin reparación; las plantillas se
  listan como ocultas; las formas se llaman `CFF Container.50`, `Swimlane List.51`, `Swimlane.10`, cada una con
  su plantilla; el contenedor informa de las dos listas como miembros, la Swimlane List informa de las calles
  en orden, y `User.numLanes`, `visCFFStyle`, `CFFVertical` y `msvSDListDirection` se leen de vuelta.
- **Cómo las trata el editor.** Las plantillas se crean aquí, no se copian de Visio: contienen
  los nombres de Visio y las filas User de estructura, pero ninguna de sus fórmulas, geometría ni
  subformas de encabezado. Cada instancia conserva todas sus celdas, de modo que las rutas de edición de formas simples existentes
  no cambian: el estampado se retira cuando una transacción carga las páginas y se repone antes de que se
  guarden, y las plantillas que escribió este paquete no responden a ningún rol en las rutas de gráficos creados por Visio
  (`CffMasterSet.roleOf`), de modo que solo `authoredId` y `authoredPart` las ven.
- **Sigue abierto.** No se probó el propio complemento de Visio (Insertar calle, gestión de colocación) actuando sobre un gráfico
  creado por el editor: necesita la UI de Visio, que aquí no se acciona, y las plantillas
  creadas aquí carecen de las fórmulas en las que ese complemento puede apoyarse. Los gráficos guardados antes de este cambio solo obtienen las
  plantillas cuando se vuelven a crear. Las fases (Insertar fase), las opciones (título, estilo, etiquetas)
  y la Dirección de un gráfico creado por Visio se siguen rechazando, como antes.

## Fases y opciones de gráfico, 2026-10-31 {#phases-and-chart-options-2026-10-31}

- **Insertar separador en un gráfico creado por Visio.** El nuevo separador es una copia del de la fase
  en la que cae (nuevos ID y GUID, misma plantilla, mismas `Relationships` con la Phase List) y toma
  la parte de esa fase hasta el punto de colocación; el separador que estaba allí conserva el resto. La
  Phase List los nombra en orden, el nuevo primero. La copia procede de observar Visio 16: con
  `Application.EventsEnabled` activado, al soltar una plantilla Separator mediante COM el
  complemento Cross-Functional (`CFF14`, `/cmd=20001`) dispone la Phase List, y los archivos guardados están
  en `__fixtures__/cross-functional-native-*.vsdx`. Las fases van de borde a borde, cada una tan ancha como
  su fase con la línea divisoria en su borde derecho; solo la primera lleva `FirstHeadingExtend`
  sobre los encabezados de las calles. `edit-swimlane-cff.test.ts` reproduce la colocación y cada celda que Visio
  cambió coincide (la única diferencia es el relleno de tema que tomó la colocación). Sin un punto de colocación, la
  fase más ancha se divide por la mitad; una fase nunca queda más estrecha de 0.4 in.
- **Opciones.** Estilo, Mostrar barra de título, Mostrar barra de separadores y Girar etiquetas de calle fijan las
  celdas propias de Visio (`visCFFStyle`, `visShowTitle`, `visShowPhase` en el marco, `visRotateLabel` en la
  Swimlane List, como números simples) y las instancias se recalculan a partir de las
  fórmulas de las plantillas. `cff-recalc.ts` ahora resuelve `CONTAINERSHEETREF(...)!` y `LISTSHEETREF()!` mediante
  las relaciones de la forma, lee `INT(INDEX(n,"a;b;c"))` y toma el `LineWeight` con tema de una parte
  de su grupo, que es lo que reproduce la cascada de estilos. Comparado con
  los archivos guardados de Visio para cada opción: el estilo, los encabezados de fase y la inserción de fase coinciden en cada
  celda; la barra de título y las etiquetas giradas coinciden salvo las cachés de encabezado que guardan una altura de texto medida
  (`visHeadingHeight`) y un parámetro de arco.
- **Geometría como la hacen las fórmulas de Visio.** Ocultar la barra de título baja la parte superior del marco en la altura de la barra
  y no se mueve nada más; ocultar los encabezados de fase sube las calles (y sus formas),
  las listas y los separadores bajo la parte superior del marco en la altura de la banda y reduce el marco y la Phase
  List desde abajo. La Phase List y los separadores de un gráfico nativo siguen situados una banda por encima
  de las calles y la Phase List sigue empezando después de los encabezados de las calles cuando se insertan, eliminan
  o redimensionan calles (antes, `relayout` aplanaba ambos). El planificador trata un marco sin
  la fila marcadora de este editor como de Visio (`swimlane.native`).
- **Gráficos creados por el editor.** Los mismos comandos funcionan y ahora escriben las filas de diagrama de flujo como números
  simples, y la Swimlane List lleva `visRotateLabel`.
- **Verificado con Visio 16 (COM).** Un gráfico de Visio con tres fases, un estilo, etiquetas giradas y
  ambas barras ocultas se abre sin reparación; la Phase List informa de sus separadores en orden, el
  contenedor de sus dos listas, y `visCFFStyle`, `visShowTitle` y `visShowPhase` se leen de vuelta. Un
  inicial creado por el editor con dos fases con nombre, un estilo y el título oculto también se abre e informa de
  las fases en orden.
- **Sigue abierto.** La Dirección de un gráfico creado por Visio sigue rechazándose: Visio intercambia las plantillas "Swimlane
  (vertical)" y "Separator (vertical)" (el `USE("Swimlane (vertical)")` del complemento) que
  este editor no copia, y fijar solo las celdas de dirección de la lista únicamente desordena las calles
  (probado mediante COM). Las fases, la barra de título y los encabezados de fase de un gráfico vertical creado por Visio
  también se rechazan: no había ningún gráfico vertical hecho con Visio disponible para confirmar la disposición de las listas. La geometría
  del título y de los encabezados de fase se tomó de la cascada de fórmulas de Visio tras fijar las celdas, no
  del comando de la cinta, cuyo diálogo de Dirección/Orientación bloquea un Visio automatizado (una
  instancia quedó esperando en él). Las cachés de texto medido no se recalculan.
