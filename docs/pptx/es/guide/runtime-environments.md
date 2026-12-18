---
title: Entornos de ejecución
description: Dónde se ejecuta pptx-viewer (navegador, Node.js, Web Worker) y el comportamiento específico de cada plataforma que se deriva de ejecutarse dentro del entorno aislado (sandbox) de un navegador.
---

# Entornos de ejecución

`pptx-viewer` se divide en un motor principal sin DOM y en enlaces de interfaz que solo funcionan en el navegador. Esta página explica dónde se ejecuta cada parte, y el comportamiento que se deriva del entorno aislado del navegador y no de una función que falte.

## Dónde se ejecuta {#where-it-runs}

| Entorno                  | Funciona    | Limitaciones                                                                                                                                                                                                                     |
| ------------------------ | ----------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Navegador                | Sí          | El conjunto completo de funciones: análisis, renderizado, edición, exportación y colaboración.                                                                                                                                   |
| Node.js (y sin servidor) | Solo núcleo | `pptx-viewer-core` (cargar, editar, guardar, conversión a Markdown/SVG, cifrado) no depende del DOM. Los enlaces de interfaz, la exportación de rasterizado (`html2canvas`) y la conversión EMF/WMF son funciones del navegador. |
| Web Worker               | Solo núcleo | Mismo alcance que Node.js: el motor no depende del DOM.                                                                                                                                                                          |

## Notas por plataforma {#platform-notes}

Estas no son carencias que haya que subsanar: se derivan directamente de ejecutarse dentro del entorno de seguridad aislado de un navegador, que no puede hacer lo que sí puede la aplicación de escritorio.

### Fuentes {#fonts}

Un navegador no tiene un catálogo de fuentes propio sobre el que dibujar, como sí ocurre en la aplicación de escritorio, así que `pptx-viewer` resuelve cada fuente de la presentación en tres pasos: usarla tal cual si está instalada en el equipo del lector; si no, descargar antes del diseño su clon verificado compatible en métricas desde Google Fonts (Calibri -> Carlito, Cambria -> Caladea, Arial -> Arimo, Times New Roman -> Tinos, Courier New -> Cousine, Georgia -> Gelasio, de modo que los saltos de línea y las dimensiones del texto sigan coincidiendo con PowerPoint); y solo si no existe ninguna de las dos, recurrir, mediante la clasificación PANOSE, a una fuente genérica de la misma clase, lo que puede desplazar las métricas.

Mientras se carga una presentación, el visualizador espera brevemente (150 ms) a las fuentes de Google Fonts que dibujan sus diapositivas, para que las fuentes que ya están en caché nunca aparezcan primero como sustitutos. Una primera descarga en una red lenta no retiene la presentación: pasados 150 ms, o de inmediato si la petición falla (sin conexión, bloqueada), la presentación se muestra con sustitutos compatibles en métricas, la barra de estado indica "Downloading fonts (1 of 2)" mientras dura la descarga, y una fuente que llega tarde se vuelve a diseñar cuando llega. Las fuentes instaladas e incrustadas no necesitan espera.

El desplegable de fuentes de Inicio, en los cinco enlaces, también lista las variantes de peso compatibles de Google Fonts, por ejemplo `DM Sans Light`, `DM Sans Medium` y `DM Sans SemiBold`. Regular conserva el nombre de familia simple; al elegir un peso, ese nombre se conserva al guardar. Los metadatos incluidos no inventan variantes para fuentes desconocidas, incrustadas o personalizadas. Un host puede activar las mismas variantes `{ family, weight }` con `buildFontCatalog({ includeWeightVariants: true })` desde `ooxml-ui/pptx/render/font-catalog`, sin importar el editor. La salida del catálogo por defecto no cambia. Consulte la [tabla de la API del selector de fuentes por peso](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/font-loading.md#font-picker-weights).

Un host con licencia de las fuentes de una presentación puede entregar los archivos al visor con la opción `fonts`, en todos los enlaces: fuentes por URL (`blob:`, `data:` en base64 o `http(s):`), bytes de fuente (`{ family, data: Uint8Array, bold?, italic? }`) u objetos `FontFace`. Se registran en el conjunto de fuentes de la página antes de mostrar una presentación cargada, de modo que su primera maquetación ya las usa, y una familia que aportan cuenta como instalada, así que no se pide a Google Fonts. Aparecen primero en el selector de fuentes de Inicio y se usan en los contornos de WordArt, las exportaciones de diapositivas como imagen y la impresión, además de en pantalla; la exportación a PDF incrusta los bytes y las fuentes `data:` y `blob:`. Cambiar la opción registra las nuevas fuentes, quita las anteriores (también de los contornos de WordArt) y vuelve a medir el texto; desmontar el visor las quita todas. No se guarda nada y no se descarga nada salvo una fuente `http(s):` que indique el host.

### Fuentes y privacidad {#fonts-and-privacy}

Obtener un clon desde Google Fonts significa que el navegador del lector contacta con `fonts.googleapis.com` y `fonts.gstatic.com`, lo que revela a Google la dirección IP del lector. Por defecto, el lector decide con la opción "Download fonts that are not installed or embedded (Google Fonts)" de File > Options > Trust Center (Archivo > Opciones > Centro de confianza), que está activada. Desactivarla surte efecto de inmediato en la presentación abierta (el visualizador quita su hoja de estilos de webfonts) y en todas las cargas posteriores, y la elección se guarda junto con el resto de opciones. Un host puede decidir en su lugar con la opción `googleFonts`, disponible en todos los enlaces:

- sin definir (el valor por defecto): decide la opción del Centro de confianza; si está activada, los clones se cargan desde Google Fonts como se ha descrito antes;
- `googleFonts: false`: ninguna petición va a Google; el texto usa las fuentes instaladas, las fuentes incrustadas en la presentación o la sustitución PANOSE, así que los saltos de línea pueden diferir de PowerPoint. La opción del Centro de confianza aparece desactivada y de solo lectura;
- `googleFonts: { baseUrl: 'https://fonts.example.com/css2' }`: la misma petición CSS2 va a un espejo autoalojado, y la opción del Centro de confianza aparece activada y de solo lectura. El espejo debe responder al formato de consulta CSS2 de Google Fonts (`?family=...&display=swap`) con CSS `@font-face` compatible, y sus archivos de fuente también deben estar autoalojados para que ninguna petición llegue a Google. Un `baseUrl` que no sea una URL `http(s)` absoluta desactiva la alternativa (la opción aparece desactivada y de solo lectura) y registra una advertencia.

La opción también rige la descarga de los contornos de glifos de WordArt y las webfonts incrustadas en las exportaciones de imagen de las diapositivas, porque ambas reutilizan la URL de hoja de estilos que resolvió el visualizador. Las dos leen las hojas CSS y los archivos de fuente con `fetch()`, así que un espejo debe enviar cabeceras CORS (`Access-Control-Allow-Origin`) para que funcionen, como hacen los propios servidores de Google.

Cómo elige el visualizador una variante de fuente para cada tramo, y cómo espera las descargas, se describe en la [carga de fuentes](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/font-loading.md). Todas las peticiones que pueden hacer los paquetes aparecen en [PRIVACY.md](https://github.com/ChristopherVR/ooxml/blob/main/PRIVACY.md).

### Contenido externo y privacidad {#external-content-and-privacy}

Una presentación puede enlazar imágenes (incluidos los rellenos de imagen y las viñetas con imagen), vídeos, audio, imágenes de póster de fotogramas y los sonidos de animaciones, transiciones e hipervínculos a otros servidores (relaciones `TargetMode="External"`) en lugar de incrustarlos. Descargarlos indica al responsable de ese servidor la dirección IP del lector y que la presentación se ha abierto. Como en Microsoft PowerPoint, el visualizador no descarga ninguno al abrir una presentación: una barra de seguridad bajo la cinta indica "Se han bloqueado las referencias a imágenes y otros elementos multimedia externos" y ofrece **Habilitar contenido**, que entonces lo muestra. No se vuelve a abrir nada: se conservan los cambios guardados y sin guardar, la diapositiva en pantalla y el historial de deshacer. La elección dura hasta que se abre otra presentación y no se guarda. [El valor predeterminado de PowerPoint](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/external-content.md) registra las fuentes. La opción "Allow external content" del Centro de confianza (desactivada por defecto) descarga sin preguntar. Un host puede decidir en su lugar con la opción `allowExternalContent`, disponible en todos los enlaces:

- sin definir (el valor por defecto): bloqueado, con la barra de seguridad, salvo que el lector haya activado la opción del Centro de confianza;
- `allowExternalContent: false`: no se descarga ningún contenido enlazado ni se muestra la barra, así que las diapositivas muestran solo contenido incrustado, y la opción del Centro de confianza aparece desactivada y de solo lectura;
- `allowExternalContent: true`: el contenido enlazado se descarga sin preguntar, y la opción aparece activada y de solo lectura.

El valor se aplica a todas las presentaciones que abre el visualizador, incluidas las abiertas para Comparar y las diapositivas reutilizadas de otro archivo; un cambio surte efecto de inmediato, sin volver a cargar la presentación. Los hipervínculos no se ven afectados: solo se abren cuando el lector los sigue. Las fuentes son otro asunto: las fuentes de la presentación que no están instaladas ni incrustadas se cargan desde Google Fonts, salvo que la opción del Centro de confianza "Download fonts that are not installed or embedded" o la opción `googleFonts` lo desactiven (consulte [Fuentes y privacidad](#fonts-and-privacy)).

En una sesión de colaboración, las direcciones enlazadas forman parte de la presentación compartida, pero el visualizador de cada participante decide por sí mismo qué descargar: cada participante ve la barra de seguridad y elige **Habilitar contenido** por su cuenta, y la elección de un participante nunca hace que el navegador de otro contacte con el servidor enlazado. `allowExternalContent` se aplica del mismo modo a cada visualizador.

### Límites de carga {#load-limits}

Un host que abre presentaciones que no son de confianza (subidas de usuarios, adjuntos) puede acotar el trabajo que puede causar una presentación con la opción `limits`, disponible en todos los enlaces y pasada directamente a `PptxHandler.load`:

| Campo                  | Valor por defecto | Limita                                                                                                                           |
| ---------------------- | ----------------- | -------------------------------------------------------------------------------------------------------------------------------- |
| `maxInputBytes`        | sin límite        | El archivo tal como se entrega al visualizador, comprobado antes de abrirlo.                                                     |
| `maxUncompressedBytes` | 500 MiB           | El archivo una vez descomprimido, comprobado a partir de los tamaños declarados y de nuevo mientras se lee cada parte.           |
| `maxEntries`           | 65.536            | Las partes (entradas ZIP) del archivo; 65.536 es también el valor más alto aceptado.                                             |
| `maxSlides`            | sin límite        | Las diapositivas listadas en `ppt/presentation.xml`, comprobadas antes de analizar ninguna diapositiva.                          |
| `maxShapes`            | sin límite        | Los elementos creados en las diapositivas (incluidos los miembros de grupos), contados a medida que se analiza cada diapositiva. |

Si no se define el campo, o si falta, se mantiene el valor por defecto, así que un visualizador sin `limits` se comporta como antes. Una presentación que supere un límite deja de cargarse en esa comprobación, y el visualizador muestra su pantalla de error de carga con un mensaje localizado que nombra el límite y el valor de la presentación, por ejemplo "Esta presentación tiene 120 diapositivas, más de las 100 que acepta este visualizador." Un valor que no sea un número finito positivo se rechaza como error en lugar de ignorarse. Los límites se aplican a la presentación que abre el visualizador (la `content` / `source` y File > Open, es decir, Abrir), no a un archivo que el usuario elija para Comparar o Reutilizar diapositivas; un cambio surte efecto desde la siguiente carga. Sin el visualizador, pase el mismo objeto como `handler.load(buffer, { limits })` (consulte [Opciones de carga](/core/loading#load-options)).

### Marcos en sandbox y la ventana de audiencia {#sandboxed-audience-window}

Un host que muestra presentaciones no confiables puede colocar el visor en un `<iframe sandbox="allow-scripts allow-popups">` sin `allow-same-origin`. El marco tiene entonces un origen opaco: no dispone de IndexedDB ni de un interlocutor `BroadcastChannel`, y su dirección puede ser `about:srcdoc` o una URL `blob:`. La opción Abrir ventana de audiencia de la Vista del presentador usa las tres de forma predeterminada (guarda la presentación en IndexedDB, mantiene sincronizada a la audiencia mediante un `BroadcastChannel` y abre la ventana de audiencia en la propia dirección de la página), por lo que en un marco así no puede funcionar por sí sola. Cuando falla el traspaso, el visor cierra la ventana de audiencia en blanco y lo notifica mediante su callback de error (`onError`, `@error`, `(error)`, `onerror`) con "La ventana de audiencia no pudo recibir la presentación, por lo que se ha cerrado."; nunca falla en silencio.

La opción `presenterSession`, disponible en todos los bindings (React, Vue, Angular, Svelte y vanilla), permite que el host se encargue del traspaso. Cada hook que se omite conserva su comportamiento predeterminado.

| Hook                                   | Lado        | Sustituye                                                                                                                                                                                                                                                                          |
| -------------------------------------- | ----------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `audienceUrl(sessionId)`               | presentador | La página que abre la ventana de audiencia (la dirección de esta página). Debe ser HTTP(S) sin credenciales; el visor añade `#pptx-audience&nonce=<sessionId>`.                                                                                                                    |
| `storeDeck(sessionId, bytes, context)` | presentador | El almacén IndexedDB. `context.audienceWindow` es el `Window` que devolvió `window.open()`, todavía en blanco: responda a la solicitud de la página de audiencia cuando se haya cargado, en lugar de enviar la presentación de inmediato.                                          |
| `loadDeck(sessionId)`                  | audiencia   | La lectura de la presentación. Un visor de audiencia sin presentación propia lo llama una vez al montarse (el visor vanilla también lee la copia de IndexedDB sin el hook; los bindings de framework dejan la carga predeterminada de la audiencia en manos del host, como antes). |
| `channel`                              | ambos       | El `BroadcastChannel` de las instantáneas (diapositiva, puntero, pantalla en negro, tinta, subtítulos). Es del host: el visor se suscribe y cancela la suscripción, pero nunca lo cierra. `createChannel()` abre uno por sesión, que el visor cierra.                              |
| `clearDeck(sessionId)`                 | ambos       | Eliminar la presentación almacenada al terminar la sesión. Hágalo idempotente.                                                                                                                                                                                                     |

Pase la misma opción al visor del presentador y al visor de la página de audiencia. En React, Vue, Angular y Svelte la opción se lee cuando se monta el visor (Vue: la presentación con diapositivas); la audiencia de Angular se conecta después de su primer renderizado, una vez establecidas sus entradas.

**Trate el traspaso como una transferencia de datos privada.** Incluye toda la presentación y las
notas del orador. Las instantáneas también pueden llevar subtítulos y tinta. El visor no elige un
transporte de red; el host es responsable de verificar al destinatario antes de compartir estos
datos. El ID de sesión correlaciona los mensajes; no autentica a un destinatario.

- **Al usar `window.postMessage` con un destinatario no opaco:** configure el origen esperado,
  incluidos esquema, host y puerto. Use exactamente ese `targetOrigin` al enviar datos privados.
  Al recibir, verifique el `event.origin` y el `event.source` esperados del remitente y
  compruebe el ID de sesión y la forma del mensaje antes de aceptarlo. Una referencia de ventana
  identifica la ventana, no el documento que está cargado en ella en ese momento.
  Consulte [las indicaciones de MDN para enviar mensajes entre ventanas](https://developer.mozilla.org/en-US/docs/Web/API/Window/postMessage#security_concerns).
- **Cuando un participante es opaco:** la cadena `"null"` no identifica un origen de confianza.
  No pase los bytes de la presentación ni las instantáneas en mensajes de ventana con comodín.
  Haga que el host de confianza establezca un canal privado y verificado para los dos
  participantes antes de transferir datos, por ejemplo suministrando un puerto por sesión a
  través de un puente del host ya autenticado. Si el host no puede verificar el traspaso,
  recházelo en lugar de reintentarlo con un comodín.

Conecte el transporte verificado del host al visor en ambos lados:

```ts
// Host-provided PptxPresenterSessionOptions for the presenter and audience roles.
createPptxViewer(frameRoot, { source, presenterSession: presenterOptions });
createPptxViewer(audienceRoot, { presenterSession: audienceOptions });
```

El modo `?hostAudience=1` de las demostraciones (`demos/pptx/shared/demo-presenter-session.ts`)
muestra solo el caso no opaco: ambas ventanas son la propia página de la demostración, por lo que
envía cada mensaje al origen de esa página y solo acepta uno de la ventana esperada en ese origen.
No es un patrón para un marco opaco.

El marco sigue necesitando `allow-popups` para abrir una ventana de audiencia. La opción no cambia
ningún indicador del sandbox; la ventana emergente puede heredar las restricciones del marco y
tener un origen opaco aunque su dirección sea HTTP(S). No relaje el sandbox solo para que esta
función funcione. Descarte la presentación almacenada y desmonte los listeners o puertos del host
cuando termine una sesión o falle el traspaso verificado. Consulte [Privacidad](../../../../PRIVACY.md)
para saber qué comparte el visor.

### Lo que muestra la ventana de audiencia {#audience-window-chrome}

La ventana de audiencia solo refleja al presentador, como en PowerPoint. En todos los bindings muestra las diapositivas y lo que el presentador comparte con ella (láser, tinta, pantalla en negro, subtítulos), y nada que reciba entrada: ni barra de herramientas de la presentación, ni controles táctiles, ni menú contextual; un clic o un deslizamiento sobre la diapositiva no hace nada (las teclas ya se ignoraban). Cuando el presentador termina la presentación y el navegador no permite cerrar la ventana, la pantalla final en negro muestra "Fin de la presentación." sin la indicación de hacer clic para salir. El `slideShowChrome()` compartido en `ooxml-ui/pptx` toma esta decisión para todos los bindings.

El presentador dibuja con el lápiz, el marcador, el borrador y el láser de la barra de herramientas de la Vista del presentador sobre la diapositiva actual de la consola, en todos los bindings. En el teléfono (una ventana de visualización de menos de 768px de ancho, o una pantalla táctil de menos de 500px de alto y menos de 1024px de ancho, que es un teléfono girado) cada binding muestra una consola de una sola columna en lugar de la de pantalla dividida, y las mismas cuatro herramientas se sitúan encima de la diapositiva actual y dibujan sobre ella de la misma forma. Esa consola ajusta la diapositiva actual a la pantalla con la relación de aspecto de la presentación: al ancho cuando el teléfono está en vertical, y a la izquierda junto a las notas, también dentro de la altura, cuando se gira en horizontal (el `mobilePresenterLayout()` compartido). Debajo aparecen la siguiente diapositiva, las notas del orador y Anterior y Siguiente. Al girar el teléfono o cambiar el tamaño de la ventana cruzando ese ancho, la consola se intercambia mientras se ejecuta la presentación. La consola de pantalla dividida ajusta su diapositiva a su panel en todos los bindings y vuelve a ajustarla cuando cambia el tamaño del panel. La ventana de audiencia dibuja esa tinta y el punto del láser sobre la propia diapositiva, no sobre toda la ventana: cuando la forma de la ventana difiere de la de la diapositiva y la diapositiva tiene franjas (letterbox), el punto y los trazos permanecen sobre el contenido que marcó el presentador. La pantalla en negro y los subtítulos siguen cubriendo toda la ventana. `presenterInkMirror()` y `createPresenterInkInput()` de `ooxml-ui/pptx` deciden la geometría y la entrada para todos los bindings.

Para dar estilo a la ventana de audiencia, use la clase `pptx-audience` o el atributo `data-pptx-audience`. El visor vanilla, React y Svelte ponen ambos en la raíz del visor; Vue y Angular, en la superposición de la presentación (Vue la teletransporta a `<body>`); vanilla también pone `pptxv-audience`.

```css
[data-pptx-audience] {
	cursor: none;
}
```

### Ejecutar acciones de programa (`ppaction://program`) {#run-program-actions-ppaction-program}

El ajuste de acción "Run program" de PowerPoint se analiza y se vuelve a escribir sin pérdidas (la ruta o el comando del programa que se escribió sobrevive a la carga y al guardado sin cambios), y el cuadro de diálogo Action Settings permite verlo y editarlo como cualquier otra acción mientras se edita. Lo que un navegador no puede hacer es lo que hace PowerPoint cuando la acción se activa durante una presentación: lanzar un ejecutable local. No existe ninguna API de la plataforma web para ello, por diseño (una página que pudiera lanzar programas locales arbitrarios sería un agujero de seguridad crítico).

En su lugar, al hacer clic en una forma de Run Program durante una presentación en marcha, se muestra un aviso no bloqueante con el comando exacto resuelto (la ruta y los argumentos que escribió el autor; OOXML los guarda como una única cadena opaca, y no hay nada que dividir) junto con un botón Copy de un solo clic. Así, el presentador ve lo que PowerPoint habría ejecutado y puede lanzarlo él mismo fuera del navegador si lo desea. El clic sigue contando como gestionado (la presentación tampoco avanza), igual que con cualquier otro tipo de acción. Está implementado una sola vez como función de decisión compartida (la intención `runProgram` de `src/ui/src/pptx/render/presentation-action.ts`, junto con `src/ui/src/pptx/render/run-program-notice.ts`), que usan por igual los cinco enlaces, y `e2e/pptx/run-program-notice.spec.ts` prueba el aviso, el botón Copy y el consumo del clic en los cinco demos.

Durante su desarrollo se detectaron y corrigieron dos errores reales. React mostraba el aviso como hermano del elemento sobre el que la presentación en marcha llama a `requestFullscreen()`, y la capa superior de un elemento en pantalla completa a nivel del sistema operativo se pinta por encima de todo lo que queda fuera de él, sin importar el `z-index` de CSS; el botón Copy era visible pero no se podía pulsar. Ahora se renderiza a través de la ranura de superposición del propio escenario de presentación, junto con el resto de elementos de interfaz que solo aparecen durante la presentación. Por otro lado, una ruta de destino que no tiene forma de URI (una ruta escrita como `notepad.exe C:\temp\notes.txt`) no se reconocía como destino de relación externa al guardar, así que el paquete escrito fallaba la validación de `TargetMode="External"` para `ppaction://program`, `hlinkfile` y `hlinkpres` por igual; la ruta de guardado ahora fuerza `External` en los tres casos.

### Reproducción de multimedia {#media-playback}

La reproducción de audio y vídeo depende del soporte de códecs del propio navegador: WMV y otros códecs antiguos pueden no reproducirse, y el contenido multimedia protegido por DRM no se reproducirá. Es un hecho de la plataforma, no una función que falte: `pptx-viewer` delega la reproducción en el elemento multimedia nativo del navegador, y un navegador solo decodifica lo que incluye un códec para ello.

## Lectura relacionada {#related-reading}

- [Limitaciones](/es/guide/limitations) - brechas abiertas y sin resolver.
- [Fidelidad de efectos visuales](/es/guide/visual-effects) - aproximaciones de efectos en CSS/SVG y la evidencia que las respalda.
