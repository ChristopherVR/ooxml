# Limitaciones

OpenTeams está en beta. Esta página enumera lo que no hace, para que puedas decidir antes de depender de él.

## No es Microsoft Teams

OpenTeams no es Microsoft Teams, no está afiliado a Microsoft y no afirma tener paridad de funciones. Implementa:

- canales, publicaciones con respuestas y paneles de hilos, reacciones, edición y borrado solo por parte del autor, búsqueda y contadores de no leídos;
- chats 1:1 y de grupo, cada uno en su propia sala a la que solo pueden unirse sus miembros;
- un feed de actividad y notificaciones dentro de la aplicación (aviso, notificación del navegador con la pestaña abierta, sonido);
- un calendario con reuniones, repeticiones, recordatorios y exportación `.ics`;
- presencia: quién está en línea, quién escribe y un estado que tú fijas (disponible, ocupado, no molestar, vuelvo enseguida, ausente, sin conexión) con una hora de restablecimiento opcional, un mensaje de estado y ausencia automática por inactividad;
- mensajes fijados en una barra en la parte superior del canal (cualquier miembro puede fijar o desfijar);
- reuniones en un canal: audio, vídeo, pantalla compartida y levantar la mano, con una pantalla previa a la unión;
- archivos compartidos en la conversación como enlaces, con los archivos de Word, Excel, PowerPoint y Visio reconocidos por nombre.

Pulsa Ctrl+Alt+E con el foco en el espacio de trabajo para saltar a la búsqueda de mensajes. Usa Arriba y Abajo para
moverte entre los resultados y pulsa Intro para abrir la conversación y enfocar la publicación o respuesta coincidente.
Pulsa Esc en el cuadro de búsqueda o en un resultado para borrar la búsqueda y devolver el foco al cuadro.
Si ningún mensaje coincide, el estado de la búsqueda lo anuncia sin mover el foco.
La búsqueda compara el texto de los mensajes, los nombres de remitente o los nombres de archivo compartidos. No lee el contenido de los archivos.
Pulsa Alt+Mayús+R para enfocar el cuadro de redacción de la conversación o del hilo visible, según el
[atajo de Microsoft Teams para la web](https://support.microsoft.com/en-us/accessibility/teams/keyboard-shortcuts-for-microsoft-teams).
El atajo no saca el foco de un campo de texto ni de un cuadro de diálogo y deja el borrador sin cambios.
Si alguien se va mientras las sugerencias de @mención están abiertas, las opciones restantes conservan una
selección de teclado válida sin sacar el foco del borrador.
Confirmar un carácter con un editor de método de entrada no publica un mensaje de estado del perfil.
Esc durante la composición no cierra el editor del estado del perfil ni la Configuración del espacio de trabajo.
En la búsqueda de Configuración, Esc borra una consulta no vacía sin mover el foco; un segundo Esc cierra la Configuración.
Con el foco en el selector de emoji, Esc lo cierra y devuelve el foco a Emoji sin cerrar el hilo ni cambiar el borrador.
Al volver a abrir Nuevo chat, la búsqueda está vacía y no hay personas seleccionadas.
Los botones Unirse de la agenda del calendario incluyen la hora de la reunión para distinguir reuniones con el mismo título.
La lista de Llamadas identifica el canal en el nombre accesible de cada botón Reunirse ahora y Unirse.
Editar o cancelar una reunión periódica enfoca la elección de la repetición; Atrás vuelve a la acción que la abrió.
Cuando F6 o Mayús+F6 entra en un panel de mensajes, el foco llega a su último mensaje. Arriba y Abajo
se mueven entonces entre mensajes sin salir de esa conversación o hilo. Un anillo de foco sigue al
mensaje o aviso del sistema enfocado, también en alto contraste. Las teclas de flecha en los botones de mensaje
mantienen su comportamiento normal.
Los botones de reacción rápida indican si has añadido esa reacción, independientemente de otras personas.
En la barra de pestañas de un canal, Izquierda y Derecha mueven el foco, Inicio y Fin saltan a los extremos,
y Intro o Espacio abre la pestaña enfocada.
Quitar la pestaña compartida activa devuelve el foco del teclado a Publicaciones.
En Agregar una pestaña, Atrás devuelve el foco del teclado a la aplicación que elegiste.
Archivar el canal activo enfoca el encabezado del canal seleccionado en su lugar.
En la lista ampliada de mensajes anclados, Esc cierra la lista y devuelve el foco al recuento de anclados.
Desanclar con el teclado devuelve el foco al recuento cuando quedan otros anclados, sin cerrar la lista.
Los botones de leído y no leído de Actividad describen la notificación sobre la que actúan.
Los botones de desanclar identifican al autor y la vista previa del mensaje, o el nombre de archivo en una publicación solo con archivo.
En Actividad, Ctrl+Alt+U muestra los elementos no leídos, Ctrl+Alt+M muestra las @menciones y Ctrl+Alt+K marca todos
los elementos como leídos. Estos atajos no se ejecutan al escribir en un campo o interactuar con un cuadro de diálogo.
El calendario marca hoy como la fecha actual para las tecnologías de asistencia cuando está a la vista.
En Hilos seguidos, una publicación sin texto se identifica por el nombre de archivo de su primer adjunto.
Los botones de leído y dejar de seguir dan a las tecnologías de asistencia el canal y la vista previa de la publicación como contexto.
Cuando dejar de seguir o marcar un hilo como leído quita una fila, el foco pasa a un hilo restante
o vuelve al encabezado Hilos seguidos si la lista queda vacía.
Los borradores sin texto de mensaje muestran el nombre de archivo del primer adjunto. Los nombres de archivo sobreviven a una recarga, pero
los archivos deben volver a adjuntarse o descartarse antes de enviar. El botón de descartar da a las tecnologías de asistencia
su conversación y vista previa como contexto. Tras descartar un borrador, el foco pasa al siguiente borrador
(o al anterior si descartaste la última fila). Cuando no quedan borradores, el foco pasa al
encabezado Borradores.

**No** implementa grabación, desenfoque de fondo, subtítulos en directo, notificaciones push ni por correo (las notificaciones funcionan solo con la aplicación abierta), invitaciones fuera del espacio de trabajo ni confirmaciones de asistencia (RSVP).

## Espacio de contenido

Word se previsualiza en solo lectura; Excel ofrece edición local y guardado de nuevas copias en el canal cuando hay almacenamiento configurado; Visio usa su visor existente. No hay coedición, sobrescritura ni guardado con control de versiones. PowerPoint se abre en una vista previa nativa; el anfitrión también puede proporcionar una página de visor incrustado. Las integraciones que faltan se indican en el panel. Abrir un archivo en la vista previa del espacio de trabajo principal enfoca su nombre de archivo. Cargar el contenido no vuelve a mover el foco. Cerrar una vista previa abierta desde Compartido o Archivos devuelve el foco a su fila de archivo, o a Buscar si esa fila ya no existe. En la vista previa de una presentación, llegar a la primera o la última diapositiva mantiene el foco en el control de navegación. Las lecturas de texto se limitan a 2 MiB y las lecturas nativas de Office a 32 MiB. La interfaz está disponible en inglés, alemán, español, francés, chino simplificado, japonés y coreano (propiedad `locale`); el texto escrito por las personas nunca se traduce.

Las vistas de archivos admiten subida directa, creación de Excel en blanco y búsqueda de metadatos cuando hay almacenamiento configurado. En Compartido, la columna de ordenación actual expone su dirección a las tecnologías de asistencia. Las subidas muestran un estado de ocupado y permiten cancelar y reintentar, sin progreso en bytes. En Compartido, una búsqueda sin archivos coincidentes lo anuncia sin mover el foco. Reintentar desde el mismo panel Compartido reutiliza los archivos cuya subida ya se había completado. Un lote abandonado o una subida que termina sin confirmación puede dejar archivos que ningún mensaje referencia; el servidor de referencia elimina sus subidas incompletas y deja que quien subió el archivo o un moderador borre el resto (`DELETE /files/<scope>/<name>`), pero no lo hace por sí solo. El servidor de referencia limita los archivos de los chats privados a sus miembros y cuenta el almacenamiento por espacio de trabajo; los archivos de canal los puede leer cualquier usuario con sesión del servidor. No están implementados las carpetas, la indexación del contenido de los documentos ni el historial de versiones de archivos.

Markdown admite encabezados, viñetas, listas numeradas planas, citas, código delimitado, énfasis básico, enlaces web, listas de tareas planas, tablas de nivel superior y enlaces web relativos al archivo. No implementa CommonMark/GFM completo, estructuras anidadas ni enlaces de referencia. El HTML sin procesar se muestra como texto.

Los sitios web y los adjuntos HTML usan un sandbox sin permiso de mismo origen, ventanas emergentes ni navegación del nivel superior. Algunos sitios bloquean la incrustación o requieren permisos que este sandbox no concede. La apertura externa sigue disponible. Las definiciones de pestañas de archivos y sitios web pueden compartirse en los canales; la plataforma de aplicaciones incrustadas, la autenticación y los permisos de Microsoft Teams no están implementados. Las comprobaciones del creador de una pestaña se ejecutan en el cliente y requieren autorización en el servidor para poder hacerse cumplir.

## Seguridad y privacidad

- **Sin cifrado de extremo a extremo.** El chat viaja como actualizaciones de Yjs a través de tu servidor, que puede leerlas y las almacena. Los archivos subidos se almacenan tal cual. El contenido multimedia de las llamadas va por DTLS-SRTP entre pares (un relé TURN no puede descifrarlo).
- **La autorización es tarea del servidor.** Con cuentas, el servidor de referencia comprueba la [autoría y el rol de moderador](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/server/README.md#authorship-and-moderators) en cada actualización. Sin cuentas, el identificador del usuario es una declaración y el cliente realiza las comprobaciones. Un cliente hostil puede escribir lo que el servidor acepte.
- **La autenticación es obligatoria por defecto.** El servidor de referencia no arranca sin cuentas, un hook `authenticate` o `authorizeSync`; `--insecure-dev` activa un modo de desarrollo abierto con una advertencia. Con cuentas firma sesiones para usuarios configurados (o tu función `authenticate`) y toma el id de usuario de la sesión, y `authorizeSync` puede decidir el acceso por sala. Un `TEAMS_TOKEN` compartido por sí solo es un único secreto almacenado en el navegador, no una autenticación por usuario, y los ids de usuario son declaraciones. No hay SSO, restablecimiento de contraseñas ni control de acceso por equipo y canal. Consulta [lo que el servidor de referencia no hace](/es/server#lo-que-el-servidor-de-referencia-no-hace). Un servidor configurado solo con `authorizeSync` ofrece sincronización sin inicio de sesión, archivos ni llamadas.
- **La presencia es orientativa y no está autenticada**, como cualquier awareness de Yjs: un cliente puede declarar cualquier nombre.
- Todo lo que envía un par se vuelve a validar al leerlo y se muestra como texto, nunca como marcado.

## Escala

- **Las llamadas en malla** conectan a cada participante con todos los demás. No necesita servidor multimedia y funciona para un puñado de personas (el límite por defecto es 12), no para un webinar.
- **El historial crece.** El servidor de referencia mantiene una instantánea por sala y la compacta al cargar la sala y cada 6 horas por defecto (`TEAMS_COMPACT_INTERVAL_MIN`).
- **Un solo proceso de servidor.** El servidor de referencia mantiene las salas en memoria y no escala horizontalmente.

## Modo local y las demos en vivo

`mode: 'local'` usa `BroadcastChannel`, de modo que solo se ven entre sí las pestañas del mismo navegador y del mismo sitio. No se envía nada a ningún servidor, los archivos se comparten solo por nombre (no hay dónde subirlos) y el documento compartido se guarda en el `localStorage` de ese navegador. Las [demos en vivo](/es/demos) funcionan así porque GitHub Pages no puede alojar un servidor.

## Llamadas entre redes

El STUN público funciona en redes abiertas. Detrás de un NAT simétrico o de cortafuegos estrictos necesitas tu propio servidor TURN; sin él, algunas llamadas no se conectarán. Las cámaras y los micrófonos requieren `localhost` o HTTPS.
