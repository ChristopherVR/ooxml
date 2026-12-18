# Componente web

`<teams-app>` es un elemento personalizado estándar, así que una página sin ningún framework (o con uno para el que este proyecto no tiene binding) puede usarlo directamente. Viene en `openteams-vanilla-viewer` (y en `ooxml-ui/teams`); cada binding de framework envuelve este mismo elemento.

```bash
npm install openteams-vanilla-viewer
```

## Marcado {#markup}

```html
<script type="module">
	import { defineTeamsApp } from 'openteams-vanilla-viewer';
	defineTeamsApp();
</script>

<teams-app
	workspace-id="acme"
	user-name="Ada"
	server-config='{"mode":"local","iceServers":[]}'
	style="display: block; height: 100vh"
></teams-app>
```

Atributos: `workspace-id`, `user-name`, `user-id`, `locale` y `server-config` (JSON).
Propiedades: `config` (un objeto, preferido frente al atributo), `uploadFile`, `openers`, `embeds`.
Si omites los ajustes del servidor, el elemento ofrece su cuadro de diálogo de ajustes, o funciona en modo local.

## Eventos {#events}

```ts
const app = document.querySelector('teams-app')!;
app.addEventListener('teams-ready', (e) => console.log('ready as', e.detail.user.name));
app.addEventListener('teams-status-change', (e) => console.log(e.detail.status));
app.addEventListener('teams-error', (e) => console.warn(e.detail.kind, e.detail.error));
app.addEventListener('teams-open-file', (e) => {
	e.preventDefault(); // ábrelo tú
	window.open(e.detail.url);
});
```

Todos los eventos burbujean y son componibles (`composed`): `teams-ready`, `teams-open-file` (cancelable),
`teams-config-change`, `teams-client-change`, `teams-status-change`, `teams-error`,
`teams-signed-in`, `teams-signed-out` y `teams-session-ended`. Los detalles están en
[Cómo funcionan los bindings](/es/bindings#events).

## Métodos y estado {#methods-and-state}

```ts
app.client; // el cliente del núcleo en marcha, o null
app.getState(); // el estado en pantalla, o null
const stop = app.subscribeState(() => render(app.getState())); // sigue los reinicios del cliente
app.openChannel(channelId);
app.startCall();
app.disconnect(); // sin conexión hasta app.connect()
app.focusWorkspace();
app.previewContent({ attachment: { name: 'Site', kind: 'other', mime: 'text/html' }, url });
```

## Ciclo de vida {#lifecycle}

Al conectar el elemento se inicia un cliente una vez que conoce al usuario (un `user-name`, una identidad
recordada, o un inicio de sesión en servidores que lo exigen). Cambiar el espacio de trabajo, el usuario
o el servidor sustituye al cliente. Quitar el elemento de la página destruye su cliente, cierra las
conexiones de sincronización y señalización, y sale de cualquier llamada.

## Colaboración {#collaboration}

Todos los que abren el mismo espacio de trabajo contra el mismo servidor comparten un único espacio de
trabajo de Yjs, con presencia y llamadas entre pares; el modo local lo comparte entre pestañas de un
mismo navegador. Consulta [Colaboración](/es/collaboration) y [Aporta tu propio servidor](/es/server).
No hay cifrado de extremo a extremo.

Para una función de montaje con diferencia de props, usa [`mountTeams`](/es/frameworks/vanilla); para
bloques de construcción, consulta [Bloques de construcción](/es/building-blocks).

## Tema

`<teams-app>` tiene un método, `setHostTheme(theme)`, que los bindings de los frameworks usan para su prop `theme`. Acepta `'light'`, `'dark'`, `'auto'` (sigue a la página) o `undefined`. Un valor que fijas prevalece sobre el tema que guardó la persona, y `undefined` devuelve el tema guardado. El método está en el mismo paquete que `defineTeamsApp`, `openteams-vanilla-viewer`:

```js
import { defineTeamsApp } from 'openteams-vanilla-viewer';

defineTeamsApp();
const el = document.querySelector('teams-app');
el.setHostTheme('dark'); // tiene prioridad sobre el tema guardado
el.setHostTheme(undefined); // vuelve a aplicarse el tema guardado
```

El elemento no tiene presencia ni asistente propios. Usa `createTeamsCollaboration` y `createTeamsAssistant`, del mismo paquete, con el elemento. Consulta [Colaboración, valores predeterminados y asistente](/es/host-features).
