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

**Reemplazar** cambia la coincidencia actual; **Reemplazar todo** cambia todas las
coincidencias del documento, en todas sus partes, en una única operación que se puede deshacer. Un
comentario solo cambia si usted podría editarlo usted mismo (su propio comentario de texto sin
formato). El texto de
reemplazo toma el formato del primer carácter coincidente. El texto fuera de la
coincidencia conserva su formato. La búsqueda funciona en modo de solo lectura; el
reemplazo está desactivado. Las comprobaciones de preservación de DOCX existentes
siguen aplicándose al exportar ediciones alrededor de contenido de origen no
compatible.

## Documentos multilingües

La dirección del párrafo y el idioma del texto son propiedades independientes. Use
**Dirección del párrafo** para el diseño de izquierda a derecha o de derecha a
izquierda, y **Dirección del fragmento** para una anulación explícita de la dirección
dentro de un párrafo. Los controles de idioma almacenan las etiquetas de idioma normal,
de Asia oriental y de escritura compleja de Word. Los metadatos de idioma no traducen
el texto ni instalan un corrector ortográfico.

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
Las cadenas en alemán, español, chino simplificado, japonés y coreano no han sido revisadas por hablantes
nativos. Cambiar el idioma de la interfaz conserva el documento actual, la selección, el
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
