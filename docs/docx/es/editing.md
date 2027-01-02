# Edición de texto

**Insertar > Páginas** ofrece Portada, Página en blanco y Salto de página. El salto de columna
está en **Disposición > Saltos**. **Insertar > Comentario** abre el mismo editor de comentarios
anclados que **Revisar > Nuevo comentario**. En Windows, **Ctrl+Alt+M** lo abre desde el cuerpo del documento con el foco. Abra un encabezado o pie de página para usar
**Vincular al anterior** en su pestaña contextual. **Insertar > Símbolos** incluye Ecuación y
Símbolo. Vídeo en línea aparece en **Insertar > Multimedia** solo cuando el anfitrión indica los sitios de vídeo que puede incrustar (`onlineVideoHosts`); sin ellos, el comando se oculta.

Todos los frameworks montan el mismo editor como componente web. Los comandos, los
atajos de teclado, la búsqueda, los metadatos de idioma y la conversión de documentos
tienen una única implementación.
Use **Ctrl+]** o **Ctrl+[** para aumentar o reducir el tamaño de fuente en un punto. Cada fragmento de texto seleccionado conserva su propio tamaño relativo y, con una selección vacía, solo cambia el siguiente texto que se escriba.

En Windows, pulse **Ctrl+Mayús+Espacio** en el editor para insertar un espacio de no separación y mantener juntas en una línea las palabras contiguas.
Pulse **Ctrl+Mayús+Intro** en Windows o **Comando+Mayús+Retorno** en Mac para insertar un salto de columna.
Pulse **Ctrl+Mayús+K** en Windows o **Comando+Mayús+K** en Mac para aplicar versalitas sin cambiar el
texto. Si el navegador captura el atajo (por ejemplo, Edge en Windows duplica la pestaña actual),
use la opción **Versalitas** del cuadro de diálogo Fuente.

## Buscar y reemplazar

Use **Buscar y reemplazar** o **Ctrl+F** (**Comando+F** en macOS) mientras el editor
tenga el foco. Escriba una frase de búsqueda y use **Buscar siguiente** o
**Buscar anterior** para recorrer las coincidencias. **Coincidir mayúsculas y minúsculas**
controla la distinción entre mayúsculas y minúsculas. **Más >>** muestra las demás opciones:
**Buscar solo palabras completas**, **Usar comodines**, **Coincidir con el prefijo**,
**Coincidir con el sufijo**, **Ignorar signos de puntuación** e **Ignorar espacios en blanco**.
**Caracteres especiales** inserta los códigos de Word (como `^p` para una marca de párrafo,
`^t` para una tabulación (que también acepta `^9`) o `^?` para cualquier carácter) en el campo que tiene el foco.
Escape cierra el panel y devuelve el foco al documento. En una búsqueda simple, Espacio en blanco (`^w`) coincide con una serie de espacios, espacios de no separación y tabulaciones. No está disponible con **Usar comodines**.

Una coincidencia en un comentario abre el panel Comentarios y marca el texto encontrado en ese comentario.

Los comodines siguen la sintaxis de Word (`?`, `*`, `@`, `<`, `>`, `[abc]`, `[a-z]`, `[!x]`,
`{n,m}`, grupos `( )` y escapes `\`). Con los comodines activados, las opciones de palabras
completas, prefijo, sufijo e ignorar se deshabilitan, como en Word. En **Reemplazar con**,
de `\1` a `\9` insertan los grupos de un patrón con comodines y `^&` inserta el texto encontrado.

La búsqueda abarca fragmentos de texto contiguos con distinto formato. Una búsqueda
normal no coincide entre párrafos, celdas de tabla ni saltos de línea forzados; `^p`
busca a través de una marca de párrafo. Evita las coincidencias que dividirían un
grafema Unicode, como parte de una secuencia combinada o de un emoji compuesto. Los criterios de Formato > Fuente, Párrafo y Estilo están disponibles en Buscar y reemplazar, solos o con texto.

Buscar recorre primero el cuerpo, luego los encabezados y pies de página (y los cuadros de texto que
contienen), las notas al pie y las notas finales (y las suyas), los comentarios y los cuadros de texto
del cuerpo. Una coincidencia en un encabezado, pie o nota abre su editor; una coincidencia en un
comentario abre el panel Comentarios en su hilo. **Buscar en** limita la búsqueda a una de ellas:
Documento principal, Encabezados y pies de página, Comentarios, Notas al pie, Notas finales o Cuadros
de texto, y solo lista las que tiene el documento. El cuadro de búsqueda del panel de navegación
enumera todas las coincidencias en **Resultados**, con su parte del documento y las palabras de
alrededor; elija una para ir a ella. Dentro del panel, Escape lo cierra y devuelve el foco del teclado
al documento.

**Seleccionar todas las coincidencias** selecciona a la vez todas las coincidencias del texto del documento principal, para cambiar su formato, copiarlas (cada una en su propio párrafo) o eliminarlas en un solo paso. Los comandos que necesitan un solo lugar, como insertar un comentario, usan la primera coincidencia. Las coincidencias en otras partes no forman parte de la selección.

**Reemplazar** cambia la coincidencia actual; **Reemplazar todo** cambia todas las
coincidencias del documento, en todas sus partes, en una única operación que se puede deshacer. Un
comentario solo cambia si usted podría editarlo usted mismo (el suyo, salvo que contenga campos, cambios con seguimiento, vínculos o cuadros de texto). El texto de
reemplazo toma el formato del primer carácter coincidente. El texto fuera de la
coincidencia conserva su formato. La búsqueda funciona en modo de solo lectura; el
reemplazo está desactivado. Las comprobaciones de preservación de DOCX existentes
siguen aplicándose al exportar ediciones alrededor de contenido de origen no
compatible.

## Edición de comentarios {#editing-comments}

**Editar** en su propio comentario abre su texto con botones de negrita, cursiva, subrayado y tachado (Ctrl+B, Ctrl+I y Ctrl+U también funcionan) y muestra el texto con formato debajo del cuadro. El texto de un vínculo se puede editar y dar formato; el vínculo conserva su destino. **Vínculo** da una dirección al texto seleccionado y, con el cursor en un vínculo, cambia o quita este: se aceptan direcciones web, de correo, de teléfono y FTP. Un comentario o respuesta nuevos se escriben primero como texto sin formato.

## Comentarios con imágenes y tablas {#comments-with-pictures-and-tables}

El panel Comentarios muestra las imágenes, gráficos, SmartArt, formas y tablas que contiene un comentario, y marca en ellos una coincidencia de búsqueda. **Editar** en su propio comentario cambia el texto que los rodea. Una línea que borre queda en blanco, y una edición que une dos párrafos se rechaza conservando su borrador. Un comentario con campos, cambios con seguimiento, controles de contenido o cuadros de texto sigue siendo de solo lectura.

## Copiar texto a otro documento {#copy-text-to-another-document}

El texto que copia en un documento y pega en otro, en la misma página o en otra pestaña o ventana del navegador, trae lo que le pertenece:

| En el texto copiado                          | En el otro documento                                                                                                                                  |
| -------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------- |
| Notas al pie y notas finales                 | Notas nuevas con el mismo texto, formato, vínculos, imágenes y tablas. Las notas que había permanecen.                                                |
| Comentarios                                  | Un comentario nuevo con sus respuestas, autor y fecha, cuando se copió todo el texto al que se aplica. De lo contrario, el comentario se queda atrás. |
| Marcadores                                   | El marcador, cuando se copió entero y el documento no tiene ninguno con ese nombre.                                                                   |
| Estilos                                      | El estilo propio del documento con ese nombre. Un estilo que no tiene se añade, con aquellos en los que se basa.                                      |
| Listas                                       | Una lista nueva para todos los elementos pegados, con el mismo formato de numeración.                                                                 |
| Cambios con seguimiento, controles de bloque | Los mismos, con ids propios.                                                                                                                          |
| Formas, cuadros de texto y gráficos          | Los mismos, que aún se pueden editar. Un gráfico recibe un libro nuevo con los valores que muestra.                                                   |

En el mismo documento, la copia de una nota es una nota nueva, y el texto que corta y pega conserva su nota. Un encabezado, un pie, una nota y un cuadro de texto no pueden contener notas, así que los números se omiten allí, como en Word. **Mantener solo texto** pega el número de una nota como texto.

Un salto de sección no se copia, solo el texto que lo rodea. Una lista nunca se une a una del otro documento, una viñeta de imagen se convierte en un carácter y un control pierde su vínculo con los datos guardados en el archivo del que venía. Mientras varias personas editan un documento, no se añade un estilo que no tiene, y su texto queda sin formato. Una tabla cuyo estilo de tabla no tiene el documento conserva solo el formato de sus propias celdas.

SmartArt, un cuadro con sombra y un grupo con una imagen o un gráfico se pueden pegar en el mismo documento, en otro y en otra pestaña. El vínculo de un dibujo así no se copia. WordArt guardado por Word 2003 no se pega en otro documento. Mientras varias personas editan un documento, ninguno de ellos se puede pegar desde otro y SmartArt no se puede copiar. Un mensaje lo indica. Para copiar SmartArt use Copiar y Pegar, no lo arrastre con Ctrl. Las notas al pie, las notas al final y los cuadros de texto admiten imágenes, gráficos y SmartArt, pero no formas, cuadros de texto, grupos ni tinta, como en Word.

Entre pestañas o después de volver a cargar la página, **Pegar** en la cinta o en el menú contextual conserva las notas, los comentarios, los marcadores y las listas cuando el navegador ofrece el formato de portapapeles del editor. Algunos navegadores solo entregan todo lo copiado con Ctrl+C al pulsar Ctrl+V. Si solo aparece el número de una nota, deshaga el pegado y pulse Ctrl+V (Comando+V en Mac).

Los datos adicionales se omiten si superan unos 32 millones de caracteres, incluidas las imágenes. Las imágenes que no sean PNG, JPEG y SVG, y los dibujos que nombran un archivo de su dispositivo, no pasan a otra pestaña. Una aplicación que incruste el editor puede desactivar esto con [`copyBetweenWindows`](./api.md).

## Campos en texto pegado y arrastrado {#fields-in-pasted-and-dragged-text}

Un campo que lee un archivo, nombra al usuario o ejecuta una macro (como INCLUDETEXT, INCLUDEPICTURE, LINK, USERNAME o MACROBUTTON) y el campo EMBED de un objeto incrustado se convierten en texto sin formato con su último resultado al pegarlos, porque cualquier página web puede poner un campo así en el portapapeles. Otros campos, como PAGE o REF, siguen siendo campos.

Los campos que copia, corta o arrastra en el documento abierto siguen siendo campos al devolverlos a él. El editor recuerda sus instrucciones exactas hasta que el documento se cierra o se vuelve a cargar; el texto de otro documento o programa nunca trae uno que no esté entre ellos. El cuerpo, un encabezado, un pie y una nota son independientes aquí: un campo movido de uno a otro deja su resultado como texto. Lo mismo ocurre con uno cuya instrucción supere 65 536 caracteres o anide campos a más de ocho niveles, y con los más antiguos después de 10 000 campos o un millón de caracteres.

## Comprobar accesibilidad {#check-accessibility}

**Revisar > Comprobar accesibilidad** abre el panel Accesibilidad. Comprueba el cuerpo, los encabezados, pies de página, notas al pie, notas finales y cuadros de texto según las reglas que Microsoft publica para Word: objetos sin texto alternativo o con un nombre de archivo como tal, tablas sin fila de encabezado y controles de contenido sin título son errores; tablas con celdas combinadas, divididas o anidadas y texto difícil de leer sobre su fondo (menos de 4,5:1) son advertencias; un documento sin estilos de título ni tabla de contenido recibe una sugerencia. Elija un resultado para ir a él. Un botón junto a él abre el texto alternativo o las propiedades del control, activa la fila de encabezado de la tabla o da al texto un color legible. El panel vuelve a comprobar mientras edita, tras una pausa más larga en un documento que tarda en comprobarse. Un resultado fuera del cuerpo nombra su lugar; al elegirlo se abre el encabezado, pie, nota o cuadro de texto en la vista Borrador. Un cuadro de texto que no se puede editar en su sitio queda seleccionado.

**Texto alternativo** (Disposición, Formato de imagen, Formato de forma y el menú contextual) describe imágenes, formas, gráficos, SmartArt y tinta. Su **Marcar como decorativo** indica a los lectores de pantalla que omitan el objeto, y el comprobador también lo omite; la descripción se conserva en el archivo. Los objetos guardados en el formato VML antiguo no tienen lugar para la marca.

No se comprueban los comentarios ni el contraste del texto sobre una imagen, un degradado o una forma sin relleno propio. La estructura de tabla no tiene corrección en el panel, tampoco las tablas de encabezados, pies y notas. Los resultados dentro de un cuadro de texto no la tienen cuando el cuadro contiene solo texto sin formato, comparte su texto con cuadros vinculados, contiene WordArt o está en un encabezado, pie o nota. La regla publicada sobre acceso restringido se refiere a archivos con administración de derechos, que están cifrados y no se pueden abrir aquí. Los hosts pueden llamar a `checkDocumentAccessibility(model)` de `ooxml-core/docx` para obtener el mismo informe, y ocultar el comando con el id de acción `check-accessibility`.

## Documentos multilingües

La dirección del párrafo y el idioma del texto son propiedades independientes. Use
**Dirección del párrafo** para el diseño de izquierda a derecha o de derecha a
izquierda, y **Dirección del fragmento** para una anulación explícita de la dirección
dentro de un párrafo. Los controles de idioma almacenan las etiquetas de idioma normal,
de Asia oriental y de escritura compleja de Word. Los metadatos de idioma no traducen
el texto ni instalan un corrector ortográfico.

### Marcas de ortografía y gramática {#spelling-and-grammar-marks}

Sin un servicio de revisión del host, el corrector del propio navegador marca las palabras mal escritas. Cuando el host conecta uno y activa la revisión mientras escribe, Word marca lo que ese servicio encuentra: una línea ondulada roja para la ortografía y una línea doble azul para la gramática. La palabra que está escribiendo se deja en paz hasta que sale de ella.

- Haga clic con el botón derecho en una palabra marcada, o ponga el cursor en ella y pulse **Mayús+F10**, para ver sugerencias, **Omitir una vez**, **Omitir todo** y, donde el servicio tenga un diccionario, **Agregar al diccionario**. Una sugerencia es un paso de deshacer, y un cambio con seguimiento mientras el Control de cambios está activado.
- **Alt+F7** va al siguiente error marcado y abre ese menú. Los lectores de pantalla anuncian las marcas como errores de ortografía o gramática.
- **Archivo > Opciones > Revisión** tiene **Revisar ortografía mientras escribe**, y oculta las marcas solo de este documento.

Las marcas nunca se guardan, imprimen, copian ni comparten con los coautores. No se revisan los fragmentos con **No revisar la ortografía ni la gramática**, las eliminaciones con seguimiento ni los documentos protegidos o finales.

El editor conserva el texto Unicode, incluidos árabe, hebreo, CJK, caracteres
combinados y emoji. Las fuentes del navegador, el modelado de glifos y el diseño
bidireccional determinan el aspecto en pantalla. Estos controles no establecen una
tipografía de escritura compleja equivalente a la de Word, ni su paginación, ni el
comportamiento de los IME del sistema operativo.

El recuento de palabras usa la segmentación de palabras Unicode del navegador, incluida
la segmentación por diccionario para escrituras sin espacios cuando está disponible.
Los recuentos pueden diferir entre versiones de ICU y respecto a Microsoft Word. Los
navegadores antiguos usan una alternativa menos precisa.

## Integración de coautoría

La [guía de colaboración](/es/collaboration) describe el protocolo de edición
versionado y cómo una aplicación conecta el editor compartido con su autoridad. Es una
API de integración, no un servicio de colaboración alojado. El control de acceso, la
red, el almacenamiento y la política de reconexión corresponden a la aplicación.

## Idioma de la interfaz

Establezca la propiedad `locale` del editor compartido (o la prop `locale` del
adaptador) en `en`, `fr`, `de`, `es`, `zh-CN`, `ja` o `ko`. Las variantes regionales y de escritura
se resuelven al idioma compatible más cercano (`fr-CA`, `de-DE`, `es-MX`, `zh-Hans`,
`zh-SG`); los idiomas no compatibles, incluido el chino tradicional (`zh-TW`,
`zh-Hant`), recurren al inglés. `EDITOR_LOCALES` enumera los códigos y
`normalizeEditorLocale()` convierte cualquier etiqueta en uno de ellos. Cada idioma
define todas las claves de texto (se comprueba en tiempo de compilación y con pruebas).
Las cadenas en alemán, español y chino simplificado no han sido revisadas por hablantes nativos. Las cadenas en japonés y coreano se leyeron completas y sus términos se cotejaron con los publicados por Microsoft (24-12-2026), pero ningún hablante nativo las ha leído; consulte [Términos en japonés y coreano](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/japanese-korean-terms.md). Cambiar el idioma de la interfaz conserva el documento actual, la selección, el
historial de deshacer y los metadatos de idioma del documento.

## Crear y modificar estilos

El selector de estilos de la pestaña Inicio de la cinta enumera los estilos de párrafo
del DOCX cargado. El editor resuelve la alineación, la dirección, el espaciado y la
sangría compatibles a través de los valores predeterminados del documento y de la
cadena de herencia del estilo seleccionado. El formato directo de párrafo sigue teniendo
prioridad. Elegir un estilo cambia su referencia, sin aplanar las propiedades heredadas
en cada párrafo.

Abra la galería o el panel **Estilos** y elija **Crear un estilo** para partir del formato de la
selección. Puede crear estilos de párrafo, de carácter, vinculados y de tabla. **Modificar estilo**
permite cambiar su nombre, el estilo base y el del párrafo siguiente, así como el formato básico
de fuente y párrafo. Se puede deshacer y rehacer tanto el cambio del estilo como su aplicación.

Al guardar se escriben las definiciones en el DOCX y se conservan los elementos originales que el
modelo no representa. La creación de estilos está disponible en documentos locales sin protección.
Un estilo de tabla nuevo se aplica a la tabla seleccionada si su estructura es editable. Su
formato de párrafo se guarda en el DOCX y puede verse de otra forma en el editor.
