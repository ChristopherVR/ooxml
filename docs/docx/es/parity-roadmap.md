# Hitos de paridad con Word

Estado revisado frente al modelo actual, el editor compartido y las pruebas de regresión el
2026-10-03. Revisado el 2026-10-15 para la continuación de notas al pie, las tablas anidadas, Actualizar campos,
el dibujo de gráficos y las páginas editables de Diseño de impresión. La equivalencia con Microsoft Word es el objetivo, no una afirmación de capacidad para
esta versión. La importación, el diseño visual, la edición, la exportación, la conservación y la accesibilidad
deben demostrarse cada una por separado. Conservar el XML no demuestra que se renderice
ni se recalcule correctamente.

## Base actual

Un único `<docx-editor>` implementa la interfaz para seis adaptadores de ciclo de vida: React, Vue,
Angular, Svelte, Solid y Vanilla. Toda la lógica del documento pertenece a `ooxml-core/docx`
y a sus subrutas de diseño y carga; `docx-core` es una reexportación ligera. La lógica compartida de dibujo,
diagramas, matemáticas y colaboración pertenece a las áreas correspondientes del núcleo.
`ole2` posee los códecs binarios heredados. Corrija un comportamiento una sola vez en el editor compartido
y después compruébelo a través de cada adaptador.

El subconjunto implementado actualmente incluye:

| Área                   | Comportamiento disponible                                                                                                                                                                                                                    | Evidencia y límite pendiente                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| ---------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Texto y formato        | Edición, deshacer/rehacer, estilos de párrafo y de carácter, fuentes y colores del tema, formato directo, metadatos de dirección e idioma, escala, espaciado, posición e interletraje de fuente, y ligaduras                                 | `editor.spec.ts`, `advanced-font-preservation.spec.ts`, `font-advanced-controls.spec.ts`, pruebas del núcleo de estilos, tema y alternancia. El modelado del navegador y las métricas de glifos de Word pueden diferir.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                         |
| Listas                 | Viñetas, numeración, definiciones multinivel, esquemas vinculados a títulos, reglas de reinicio y alineación de marcadores                                                                                                                   | `numbering-restart.spec.ts`, `heading-numbering.spec.ts`, `multilevel-list-dialog.spec.ts`, pruebas de numeración del núcleo. Parte de la numeración vinculada a estilos o personalizada sigue siendo limitada.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| Tablas                 | Comandos de filas y columnas rectangulares, propiedades de alto, repetición y división de filas, márgenes predeterminados y de celdas seleccionadas, bordes de celda y sombreado sólido de celda o tabla                                     | `table-properties.spec.ts`, `table-borders.spec.ts`, `table-shading.spec.ts`, `table-cell-margins.spec.ts`, pruebas de conservación de tablas del núcleo. Las tablas combinadas y anidadas admiten los comandos de fila, columna, combinación y división (consulte [conservación](/es/preservation)); insertar una columna a la izquierda de una celda combinada o a través de ella sigue rechazándose; las tablas con desplazamientos de fila, cambios controlados de fila o marcado en línea en las celdas siguen protegidas. No hay plumas de borde por lado ni editor de relleno de trama.                                                                                                                                                                                                                                                                                                                                  |
| Secciones e historias  | Configuración de página y saltos por sección, encabezados, pies y notas editables, variantes de primera página, par y predeterminada, Vincular al anterior, campos de número de página                                                       | Contratos de navegador para el contexto de encabezado y pie, las variantes, el vínculo y el historial, y pruebas del núcleo de creación y edición de historias. Faltan las galerías decorativas y el diseño completo de historias de Word.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      |
| Referencias y revisión | Resultados de campo editables, tabla de contenido y tabla de ilustraciones, títulos y referencias cruzadas, Actualizar campos explícito, comentarios y comandos de cambios controlados                                                       | `fields.spec.ts` y pruebas del editor compartido y del núcleo de campos, títulos, comentarios y revisiones. Los modificadores de campo no admitidos y el recálculo automático siguen siendo limitados.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| Imágenes y objetos     | Imágenes, diseño admitido de imágenes flotantes, vínculos y marcadores, cuadros de texto simples en línea, visualización, inserción y edición de nodos, texto, diseño, estilo y color de SmartArt, edición de gráficos y de ChartEx admitido | Las pruebas de navegador del núcleo compartido de gráficos y diagramas y del producto cubren el historial y el guardado y la reapertura en seis bindings. El panel Formato expone los efectos admitidos, 3D de forma, texto, relleno de trama, análisis, marcadores y títulos de eje; la asignación de medios de imagen, más casos combinados y la fidelidad nativa de tipografía y efectos siguen siendo limitadas. SmartArt usa el intérprete neutral con alternativa explícita y cachés 2D generadas de forma conservadora; Estilos y Cambiar colores conservan las anulaciones de nodo. Siguen incompletos más estilos nativos, la creación de 3D complejo y texto enriquecido, y los dibujos en historias de página. Las comprobaciones semánticas de reapertura nativa en Word y Excel se delimitan en el [registro de entrega compartido](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md). |
| Archivo y preferencias | Inicio de Archivo, Información y propiedades, Nuevo, Abrir, Guardar, Guardar como, Exportar e Imprimir; idioma de visualización, tema, autor de revisión, preferencias de ortografía, regla, marcas y miniaturas                             | `file-tab.spec.ts`, `document-properties.spec.ts`, pruebas de Backstage y del marco. Las preferencias se aplican a esta sesión del editor; faltan los archivos recientes y el uso compartido de cuenta o en la nube. La protección de formularios, de solo lectura, de solo comentarios y de solo cambios controlados se aplica (`form-fields.spec.ts`); la lista de estilos permitidos de las restricciones de formato se conserva pero no se aplica.                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| Búsqueda y coautoría   | Buscar y reemplazar compatible con Unicode, con comodines y criterios de formato, sincronización de pasos basada en una autoridad y cursores de otros participantes                                                                          | Pruebas de búsqueda, del controlador y de colaboración, además de la demostración local de coautoría. Buscar abarca el cuerpo y las demás historias, pero aún no los comentarios, los cuadros de texto dentro de las historias ni el cuadro Buscar del anfitrión (solo el cuerpo). La red, los permisos, la persistencia y la coordinación del guardado compartido corresponden al anfitrión.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                   |

Los gráficos dentro de grupos de dibujo aparecen en el editor, en Diseño de impresión y en los PDF exportados.

Hay siete idiomas de visualización disponibles: inglés, francés, alemán, español,
chino simplificado, japonés y coreano. Se trata de la localización de la interfaz, independiente del idioma del
documento y de la ortografía. La ortografía usa el servicio del navegador; no se incluye ningún
motor de gramática ni de revisión equivalente al de Word.

Las ecuaciones en línea y de presentación importadas se renderizan ahora con MathML nativo mediante
`ooxml-core/math`. **Insertar > Ecuación** añade ecuaciones nuevas desde LaTeX o desde la galería, y la
ecuación seleccionada se puede editar. Una ecuación importada que no se edita conserva su OMML
original cuando se edita y guarda el texto que la rodea. Las vistas previas de ecuaciones no admitidas muestran un aviso
visible. Diseño de impresión dibuja las ecuaciones como SVG a partir del modelo de cajas compartido de `ooxml-core/math`
(el marcador `[Equation]` solo aparece cuando no hay ningún objeto dibujado disponible); esto no
reproduce el diseño de ecuaciones de Word.

Diseño de impresión y PDF también dibujan los campos EQ heredados sin resultado guardado. Admiten
tachados superpuestos y usan el renderizador de ecuaciones compartido para fracciones, raíces
cuadradas e indexadas, matrices centradas, corchetes predeterminados y cuadros. Estas estructuras pueden
anidarse entre sí. Al guardar se conservan los códigos de campo. El espaciado y la alineación
personalizados de las matrices, los tachados superpuestos anidados, el formato mixto de operandos y otros
modificadores siguen siendo limitados.

Las guías fonéticas de Word (`w:ruby`) que solo contienen texto permanecen unidas al editar el párrafo.
La API `editRubyText` actualiza la lectura o la base a través de fragmentos con formato. Diseño de
impresión y PDF respetan la elevación de la lectura y las cinco alineaciones horizontales, y reparten
los caracteres por el nivel más estrecho cuando se pide. Las lecturas laterales (`rightVertical`)
aparecen a la derecha de la base. Los caracteres kana y bopomofo se mantienen derechos y el texto
latino gira en sentido horario. Las guías con campos o dibujos siguen sin admitirse.
Diseño de impresión también combina y gira fragmentos de
Asia oriental, ajusta el texto agrupado a un ancho indicado y reserva espacio para las marcas de énfasis.

Diseño de impresión ya pagina mediante `ooxml-core/docx/layout`, incluidas
secciones y columnas, reglas de mantener con, fragmentación de filas de tabla, encabezados de tabla repetidos,
notas al pie, encabezados y pies, campos de página e imágenes flotantes admitidas. La superficie
de edición principal sigue siendo continua, y las páginas de Diseño de impresión también son editables: el cursor,
la selección y el IME pasan por la entrada ProseMirror del editor y se pintan en las páginas
(`print-editing.spec.ts`, `print-cursor.spec.ts`). Los encabezados, pies, notas al pie y notas finales
se editan en su lugar en las páginas (haga doble clic en un encabezado o pie; pulse el texto de una nota),
y las imágenes flotantes se pueden seleccionar allí (consulte la [lista de paridad terminada](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md)). Las combinaciones horizontales y verticales admiten edición, también en los encabezados de tabla repetidos y en las celdas que continúan en otra página (`print-table-editing.spec.ts`). La colocación del cursor en los límites de línea y de página es heurística. La paginación es aproximada.

Diseño de tabla y Presentación de tabla aparecen cuando la selección entra en una tabla. En las tablas
rectangulares del cuerpo, las pestañas ofrecen estilos integrados, estilos del documento, opciones de aspecto del estilo,
sombreado y bordes de celda, tamaño de filas y columnas, Autoajustar, alineación de celdas, márgenes,
repetir encabezados, fórmulas posicionales, ordenación de texto y numérica, y conversión a texto.
Las vistas previas de estilo se aproximan a la galería de Word. Copiar bordes aplica la pluma a
los bordes existentes. Dibujar tabla a mano alzada y el Borrador no están disponibles. Los resultados de las fórmulas
se almacenan en caché al insertarlas. Consulte `table-tabs.spec.ts`,
`table-cell-alignment.spec.ts` y las pruebas de edición de tablas del núcleo.

Diseño de impresión y PDF usan las reglas de Autoajuste de Word para los huecos iniciales y finales (twips, porcentajes y huecos sin ancho), para las celdas combinadas cuyo ancho preferido difiere del de sus columnas y para columnas porcentuales junto a otras. Una tabla automática alineada a la izquierda en el modo de compatibilidad 15 puede aprovechar el espacio adicional de una sangría negativa. Las columnas automáticas y porcentuales de una tabla anidada en una tabla fija aún necesitan trabajo. El espaciado entre celdas (`w:tblCellSpacing`) se dimensiona y dibuja como Word lo guarda y exporta, y se define en Propiedades de tabla.

Los comandos de portapapeles de la barra de herramientas y del menú contextual conservan el formato HTML admitido y las tablas en el cuerpo y en las historias (`formatted-clipboard.spec.ts`); las API del navegador que solo admiten texto sin formato siguen funcionando. El HTML externo no garantiza la conservación de las propiedades u objetos OOXML no admitidos. Una tabla pegada conserva sus bordes, anchos de columna, altos de fila, márgenes de celda, espaciado, sombreado y alineación, ya venga de este editor, de Word, de una página web o de una hoja de cálculo; una trama pasa a ser un color liso y no se toma la posición flotante. Tras pegar desde Word, Ctrl y después K, M o T vuelven a aplicar el formato original, combinan el formato o conservan solo el texto. Pegado especial también puede usar RTF. Word 16 volvió a abrir muestras del navegador con los estilos de párrafo seleccionados, una nota al pie y una imagen incrustada (`word-paste.spec.ts`). Un campo de Word completo sigue siendo un campo; los campos que recuperan archivos o ejecutan comandos, los campos de formulario y los campos que la selección corta pegan su resultado. Un campo INCLUDETEXT, USERNAME, MACROBUTTON o EMBED copiado o arrastrado dentro del documento abierto sigue siendo un campo allí; entre el cuerpo y un encabezado, pie o nota deja su resultado como texto. Combinar formato sigue la descripción de Microsoft: conserva el énfasis que está en una parte del texto y toma el formato anterior al cursor. El texto copiado en un documento trae sus notas, comentarios, marcadores, estilos, listas y dibujos a otro, también en otra pestaña del navegador (`copied-notes.spec.ts`, `copied-between-windows.spec.ts` y [Copiar texto a otro documento](/es/editing#copy-text-to-another-document) para los límites). Los encabezados, pies y notas también toman los estilos e imágenes; las notas del HTML propio de Word siguen siendo texto allí, y las del texto copiado en este editor se omiten, como en Word. Pegado especial ofrece una imagen PNG o SVG copiada. Las imágenes que Word solo referencia por ruta local no se pueden recuperar.

## Próximas prioridades de implementación

Esta es la única lista viva de trabajo pendiente. La [lista de paridad terminada](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md) registra el
detalle y los límites de cada función ya construida.

1. **Diseño fiable.** Las páginas de Diseño de impresión son editables (cursor, selección, IME e
   historias). Queda trabajo en la colocación del cursor en los límites de línea y de página, el guionado (las páginas con guionado inteligente aún difieren en la posición de los glifos), el texto entre varias imágenes en una misma línea, el autoajuste de tablas, objetos flotantes dentro de celdas de tabla,
   diseño de cuadros de texto, texto vertical y de Asia oriental, escrituras complejas y sustitución de fuentes
   frente a referencias renderizadas por Word.
2. **Conservación del documento con ediciones más ricas.** Existen la combinación y división de celdas y los comandos de fila y
   columna. Propiedades de tabla establece la alineación izquierda, centrada y derecha de la tabla y edita la sangría izquierda de las tablas rectangulares alineadas a la izquierda. Queda trabajo en el formato contextual para tablas combinadas o anidadas, y las revisiones modeladas de la estructura de tabla (`cellIns`, `cellDel`,
   `cellMerge`, `tblPrChange`, `trPrChange`, `tcPrChange`), las tablas que siguen
   rechazadas (`gridBefore`/`gridAfter`, `hMerge`, SDT de fila, marcado en línea en las celdas),
   el deshacer que tiene en cuenta la identidad y las pruebas de guardado y reapertura, y la cobertura del portapapeles con formato entre
   párrafos, celdas e historias. La importación de `.doc` heredado se limita al texto del cuerpo principal y necesita
   tablas, encabezados, imágenes, campos y formato.
3. **Dibujos y objetos incrustados.** SmartArt, los gráficos clásicos y la edición de ChartEx admitido
   se ejecutan sobre el núcleo neutral respecto al formato y los elementos compartidos de `ooxml-ui`. Las galerías de estilo y color de SmartArt
   y las cachés 2D generadas admitidas están implementadas. Lo siguiente son más estilos nativos, tipografía y 3D
   complejos, la creación de relaciones de imágenes y formas más allá de la geometría predefinida. Añada cada uno solo después de que los contratos de modelo, analizador, diseño y
   serializador conserven el paquete de origen. Mantenga los controles de la interfaz en `ooxml-ui`
   y los adaptadores de framework en el visor.
4. **Amplitud de creación en Word.** Word puede crear y modificar estilos desde la cinta Inicio, y
   la exportación DOCX escribe catálogos de estilos, estilos latentes y ediciones del tema. Diseño ofrece un catálogo
   compartido de nombres de temas actuales e históricos, combinaciones personalizadas de colores y fuentes con nombre y
   reutilización gestionada por el anfitrión, controles de espaciado entre párrafos y valores predeterminados para nuevos documentos en blanco. Buscar
   temas importa paletas, fuentes y matrices de estilos de archivos `.thmx` autónomos, incluidos los archivos
   guardados por PowerPoint 16. PowerPoint 16 aplicó una exportación de Guardar tema actual mediante COM y
   devolvió el color de énfasis esperado.
   La galería Efectos muestra los estilos de efecto de DrawingML, y las formas de Word pintan sombras exteriores e
   interiores normales, iluminados y bordes suaves. Siguen pendientes los valores exactos de los temas históricos, las variantes de tema y los recursos
   relacionados, y el renderizado de la reflexión, los DAG de efectos y los estilos 3D. Los nombres integrados
   siguen la [galería Diseño de Word](https://support.microsoft.com/en-gb/word/training/design-and-edit-in-word)
   y el [catálogo histórico documentado](https://learn.microsoft.com/en-us/answers/questions/4838663/office-2013-themes-missing).
   Correspondencia admite cartas, directorios, sobres y hojas de etiquetas predefinidas, destinatarios locales o del
   anfitrión, campos nativos de dirección y saludo, solicitudes de combinación interactivas, salida DOCX e
   impresa, y borradores de correo electrónico o entrega proporcionada por el anfitrión. Siguen pendientes las etiquetas personalizadas, la configuración de alimentación
   de sobres específica de la impresora y los formatos regionales completos de dirección y saludo.
   **Revisar > Comparar** compara dos archivos DOCX, o el documento actual y un archivo, muestra una vista previa de los cambios
   y exporta una copia aparte con cambios controlados. Word 16 y los seis bindings aceptan y rechazan sus
   revisiones (`e2e/docx/compare-documents.spec.ts`). Combinar documentos y los límites exactos de los cambios
   a nivel de carácter siguen pendientes.
   Referencias puede generar un índice, citas, una bibliografía y una tabla de autoridades a partir de
   campos de Word y fuentes del documento. El fixture de navegador de Referencias se vuelve a abrir en Word 16 y conserva
   el mismo texto de resultado visible después de `Fields.Update`. Word añade delimitadores de párrafo y de sección
   al regenerar los campos de bloque. Siguen pendientes más formatos de bibliografía, las fuentes compartidas, los extremos exactos de los marcadores,
   el formato mixto de autoridades y los modificadores de campo menos comunes.
   Disposición, Formato de imagen y Formato de forma ofrecen comandos Organizar para imágenes y formas.
   Formato de imagen aplica los 28 estilos de imagen, establece un borde y efectos individuales, ajusta el brillo,
   el contraste, el color y la transparencia, restablece la imagen y la redimensiona proporcionalmente.
   Las ediciones guardadas desde el navegador se vuelven a abrir en Word 16 (`e2e/docx/picture-drop-wrap.spec.ts`).
   Siguen pendientes Quitar fondo, las galerías completas de efectos artísticos y de color, la compresión, el reemplazo,
   el diseño de imagen y el formato directo de imágenes VML. La paridad completa del recorte (los controladores de recorte de Word, Recortar a forma, recorte por porcentaje o longitud) también sigue pendiente.
   Los ajustes de posición predefinidos funcionan en Borrador, Diseño web y Diseño de impresión. Alinear, Agrupar y el cambio
   entre anclas fijas y móviles siguen necesitando Diseño de impresión. Siguen pendientes
   la agrupación de imágenes u objetos con formato, las celdas de tabla con texto vertical en Diseño
   de impresión y PDF, y una mayor cobertura de los objetos anclados a la página.
   Otro trabajo pendiente incluye recalcular los campos IF, `=`, DOCPROPERTY e INCLUDE,
   y Buscar y reemplazar en comentarios, cuadros de texto dentro de las historias y el cuadro Buscar del anfitrión, y la inspección de accesibilidad. El contenido importado no admitido debe
   seguir visible o identificado explícitamente y conservado.
5. **Revisión e integración para producción.** Añadir servicios de revisión, comparación y protección,
   y persistencia de la aplicación como contratos explícitos. Completar la cobertura entre navegadores,
   de teclado y lector de pantalla, de documentos grandes y de edición simultánea antes de
   anunciar una fiabilidad de nivel sustitutivo.

## Vistas del documento

La pestaña Vista y la barra de estado ofrecen Borrador, Diseño de impresión, Diseño web, Modo lectura,
Esquema y Concentración. Diseño web fluye a lo ancho del editor y muestra el
color de página del documento. Borrador y Diseño web aplican las reglas de alineación vertical de Diseño de impresión a las imágenes y formas flotantes, y estiman los límites de página a partir de la altura del texto fluido. Modo lectura distribuye el cuerpo en una o dos columnas por
pantalla, con botones de página y navegación por teclado. Escape vuelve a la
vista anterior del editor. Concentración oculta la cinta y los paneles circundantes
y mantiene editable el diseño actual.

Esquema muestra los títulos de nivel superior y los bloques del cuerpo. Admite el filtrado por nivel,
expandir y contraer ramas, el formato del texto y la visualización de la primera línea, las ediciones de nivel
de esquema que se pueden deshacer, y mover ramas de títulos adyacentes dentro de una sección.
Las ediciones de nivel conservan el estilo existente del párrafo. Los comandos de estructura de Esquema
no están disponibles mientras se controlan los cambios, se colabora o se edita un documento
restringido. Modo lectura usa el diseño de columnas del navegador y muestra el cuerpo principal.

## Aceptación para la equivalencia con Word

Crear un corpus versionado de archivos DOCX creados en Word con páginas de referencia
renderizadas por Word y expectativas semánticas. Incluir documentos empresariales corrientes y casos
difíciles: varias secciones, tablas complejas, historias vinculadas, cambios controlados, campos,
dibujos flotantes, SmartArt, gráficos y ecuaciones, RTL y CJK, sustituciones de fuentes y archivos
grandes. Contrastar con otro renderizador cuando sea útil, pero Word es la referencia
principal para el objetivo indicado.

Para cada función admitida, exigir:

- Diagnósticos de importación y el modelo y texto esperados, incluido el contenido no admitido.
- Edición desde la interfaz, deshacer/rehacer, selección y comportamiento del teclado en los seis bindings.
- Validación de la exportación, reapertura en Word y en este editor, y comprobaciones de que las partes,
  relaciones y tipos de contenido no relacionados y el XML de origen opaco permanecen intactos.
- Recuentos de páginas, posiciones de líneas y formas, y comparaciones visuales con tolerancias
  registradas. Una prueba de serializador superada no establece la paridad visual.
- Cobertura de accesibilidad, portapapeles e IME; versiones del navegador y de las fuentes registradas
  con las referencias visuales para poder investigar las diferencias.

El corpus de referencia de Word, cómo regenerarlo y sus resultados actuales están en
[verificación](/verification) (inglés).

Las comprobaciones COM de Word existentes documentadas en la [lista de paridad terminada](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md)
validan propiedades exportadas concretas. Son una evidencia útil para esos casos,
no un corpus completo de comparación de documentos renderizados ni una prueba de paridad total.

## Puertas de publicación

Ejecutar las comprobaciones de CI del repositorio, los contratos de navegador de los frameworks y las comprobaciones
independientes de consumidor empaquetado. Consumir una versión publicada del núcleo, restaurar las dependencias `file:`
temporales antes de confirmar y rechazar la lógica de núcleo o binaria copiada. Ninguna función no admitida
puede desaparecer en silencio. Registrar las aproximaciones conocidas en la interfaz y la documentación y
exigir evidencia para cada afirmación de capacidad.

La [lista de paridad terminada](https://github.com/ChristopherVR/ooxml/blob/main/docs/project/parity-done.md) registra el comportamiento implementado y sus
límites. [Edición de texto](/es/editing) y [colaboración](/es/collaboration) describen los
contratos de integración actuales.
