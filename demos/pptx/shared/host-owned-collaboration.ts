import {
	createHostOwnedShellControls,
	downloadHostPresentation,
} from './host-owned-shell-controls';
import type { HostOwnedShellHandle } from './host-owned-shell-controls';

type HostStatus = 'connecting' | 'connected' | 'disconnected' | 'error';

export const externalSessionRequested = (): boolean =>
	new URLSearchParams(location.search).get('externalSession') === '1';

function serverUrl(params: URLSearchParams, configured: string): string {
	const raw = params.get('server') ?? (configured || 'ws://localhost:1234');
	const url = new URL(raw);
	const loopback = ['localhost', '127.0.0.1', '[::1]'].includes(url.hostname);
	const configuredHost = configured ? new URL(configured).host : '';
	if (
		url.protocol !== 'wss:' &&
		!(url.protocol === 'ws:' && (loopback || url.host === configuredHost))
	) {
		throw new Error('Use a secure WebSocket relay or a local development server.');
	}
	return url.toString().replace(/\/$/u, '');
}

/** A complete host-owned session: the viewer receives only the public config. */
export async function createHostOwnedDemo(configuredServer = '') {
	const [{ Awareness }, { WebsocketProvider }, Y] = await Promise.all([
		import('y-protocols/awareness'),
		import('y-websocket'),
		import('yjs'),
	]);
	const params = new URLSearchParams(location.search);
	const roomId = params.get('room') || 'host-owned-demo';
	const relay = serverUrl(params, configuredServer);
	const sample = params.get('sample') === '1';
	// Every peer needs the same package resources; intent controls who may seed it.
	const response = await fetch(`${import.meta.env.BASE_URL}sample-deck.pptx`);
	if (!response.ok) {
		throw new Error(`Sample load failed: ${response.status}`);
	}
	const source = new Uint8Array(await response.arrayBuffer());
	const doc = new Y.Doc();
	const useOverlay = params.get('overlay') === '1';
	const packageBackedMedia = !useOverlay && params.get('packageBackedMedia') === '1';
	const shouldCreate =
		params.get('intent') === 'create' || (sample && params.get('intent') !== 'join');
	// A joiner restores the provider document before materializing a local editor.
	if (useOverlay && !sample) {
		const restore = new WebsocketProvider(relay, roomId, doc, { disableBc: true });
		try {
			await new Promise<void>((resolve, reject) => {
				const timer = setTimeout(() => reject(new Error('Overlay sync timed out.')), 30_000);
				restore.on('sync', (synced: boolean) => {
					if (!synced) return;
					clearTimeout(timer);
					resolve();
				});
			});
		} finally {
			restore.destroy();
			restore.awareness.destroy();
		}
	}
	const overlay = useOverlay
		? await import('ooxml-core/pptx/editor/render/collaboration-overlay').then(
				({ openPptxOverlay }) =>
					openPptxOverlay({
						source,
						room: doc,
						initialize: sample,
						onError: (error) => console.error(error),
					}),
			)
		: undefined;
	const awareness = overlay?.awareness ?? new Awareness(doc);
	awareness.setLocalStateField('hostData', 'retained');
	const provider = new WebsocketProvider(relay, roomId, doc, { awareness, disableBc: true });
	const listeners = new Set<() => void>();
	let status: HostStatus = 'connecting';
	let paused = params.get('paused') === '1';
	let editorMounted = true;
	let updates = 0;
	const notify = (): void => {
		listeners.forEach((listener) => listener());
	};
	const onStatus = (event: { status: string }): void => {
		status =
			event.status === 'connected'
				? 'connected'
				: event.status === 'connecting'
					? 'connecting'
					: 'disconnected';
		notify();
	};
	const onUpdate = (): void => {
		updates += 1;
		notify();
	};
	provider.on('status', onStatus);
	provider.on('sync', notify);
	doc.on('update', onUpdate);
	const getSnapshot = (): { status: HostStatus; synced: boolean } => ({
		status,
		synced: provider.synced && !paused,
	});
	const subscribe = (listener: () => void): (() => void) => {
		listeners.add(listener);
		return () => {
			listeners.delete(listener);
		};
	};
	const destroyConnection = (): void => {
		provider.off('status', onStatus);
		provider.off('sync', notify);
		doc.off('update', onUpdate);
		listeners.clear();
		provider.destroy();
		if (overlay) overlay.destroy();
		else awareness.destroy();
		doc.destroy();
	};
	const seedPackage = packageBackedMedia && shouldCreate && params.get('role') !== 'viewer';
	// A creator must see the authoritative room before preparing a package-backed seed.
	async function seedOrWaitForSync(): Promise<void> {
		if ((seedPackage || params.get('attachSynced') === '1') && !provider.synced) {
			await new Promise<void>((resolve, reject) => {
				const onSync = (synced: boolean): void => {
					if (synced) {
						clearTimeout(timer);
						provider.off('sync', onSync);
						resolve();
					}
				};
				const timer = setTimeout(() => {
					provider.off('sync', onSync);
					reject(new Error('Host room sync timed out.'));
				}, 30_000);
				provider.on('sync', onSync);
			});
		}
		if (!seedPackage) return;
		const [{ PptxHandler }, { YDOC_SLIDES_KEY, preparePackageSlides, writeSlidesToYDoc }] =
			await Promise.all([
				import('ooxml-core/pptx'),
				import('ooxml-core/pptx/editor/render/collaboration-sync'),
			]);
		if (doc.getArray(YDOC_SLIDES_KEY).length === 0) {
			const handler = new PptxHandler();
			try {
				const { slides } = await handler.load(source.buffer);
				const prepared = preparePackageSlides(slides, source, 2 * 1024 * 1024);
				if (typeof prepared === 'string') {
					throw new Error(`Could not seed package-backed demo: ${prepared}`);
				}
				if (doc.getArray(YDOC_SLIDES_KEY).length === 0) {
					writeSlidesToYDoc(prepared, doc, {
						createMap: () => new Y.Map(),
						createArray: () => new Y.Array(),
						createText: () => new Y.Text(),
					});
				}
			} finally {
				handler.dispose();
			}
		}
	}
	try {
		await seedOrWaitForSync();
	} catch (error) {
		destroyConnection();
		throw error;
	}
	const config = {
		roomId,
		serverUrl: relay,
		userName: params.get('name') || 'Host demo',
		role: params.get('role') === 'viewer' ? ('viewer' as const) : ('collaborator' as const),
		sessionIntent: !overlay && shouldCreate ? ('create' as const) : ('join' as const),
		packageBackedMedia,
		externalSession: overlay?.session({ getSnapshot, subscribe }) ?? {
			doc,
			awareness,
			getSnapshot,
			subscribe,
		},
	};
	let panel: HTMLElement | null = null;
	let disposePanel: (() => void) | undefined;
	return {
		config,
		editable: params.get('editable') !== '0',
		source,
		fileName: 'sample-deck.pptx',
		/** Visible host controls, separate from the editor whose lifetime they govern. */
		attachControls(
			onMountChange: (mounted: boolean) => void,
			getContent?: () => Promise<Uint8Array | undefined>,
			shell?: Pick<HostOwnedShellHandle, 'setScale'>,
		): void {
			panel = document.createElement('section');
			panel.setAttribute('aria-label', 'Host-owned collaboration');
			panel.style.cssText =
				'position:fixed;inset:0 0 auto;z-index:100000;padding:8px 12px;background:#f8fafc;color:#0f172a;font:13px system-ui;display:flex;gap:12px;align-items:center;flex-wrap:wrap;min-height:64px;box-sizing:border-box;border-bottom:1px solid #cbd5e1';
			const readiness = document.createElement('button');
			const mount = document.createElement('button');
			const connection = document.createElement('button');
			const save = document.createElement('button');
			save.textContent = 'Save shared snapshot';
			const output = document.createElement('output');
			output.setAttribute('aria-label', 'Host session state');
			const onSaveError = (reason: unknown): void => {
				output.textContent = `Save failed: ${String(reason)}`;
			};
			const shellControls =
				getContent && shell
					? createHostOwnedShellControls({ getContent, setScale: shell.setScale }, onSaveError)
					: undefined;
			for (const button of [readiness, mount, connection, save]) {
				button.type = 'button';
				button.style.cssText =
					'padding:6px 10px;border:1px solid #94a3b8;border-radius:4px;background:white;color:#0f172a;cursor:pointer';
			}
			const render = (): void => {
				readiness.textContent = paused ? 'Resume readiness' : 'Pause readiness';
				mount.textContent = editorMounted ? 'Unmount editor' : 'Remount editor';
				connection.textContent = provider.shouldConnect
					? 'Disconnect session'
					: 'Reconnect session';
				save.disabled = !editorMounted;
				shellControls?.setMounted(editorMounted);
				if (overlay || packageBackedMedia) {
					output.dataset.roomBytes = String(Y.encodeStateAsUpdate(doc).byteLength);
				}
				output.textContent = `Host: ${status}; synced: ${getSnapshot().synced}; client: ${doc.clientID}; updates: ${updates}; host data: ${awareness.getLocalState()?.hostData}; editor: ${editorMounted ? 'mounted' : 'unmounted'}`;
			};
			readiness.onclick = () => {
				paused = !paused;
				notify();
			};
			// Readiness can change while the editor retains keyboard focus.
			readiness.onmousedown = (event) => event.preventDefault();
			save.onmousedown = (event) => event.preventDefault();
			mount.onclick = () => {
				editorMounted = !editorMounted;
				onMountChange(editorMounted);
				render();
			};
			connection.onclick = () => {
				if (provider.shouldConnect) {
					provider.disconnect();
				} else {
					provider.connect();
				}
				render();
			};
			save.onclick = () => {
				if (getContent) {
					void downloadHostPresentation(getContent, 'sample-deck.pptx').catch(onSaveError);
				}
			};
			disposePanel = subscribe(render);
			panel.append(readiness, mount, connection, output);
			if (getContent) {
				panel.append(save);
			}
			if (shellControls) {
				panel.append(shellControls.element);
			}
			document.body.append(panel);
			render();
		},
		dispose(): void {
			disposePanel?.();
			panel?.remove();
			destroyConnection();
		},
	};
}

export type HostOwnedDemo = Awaited<ReturnType<typeof createHostOwnedDemo>>;
