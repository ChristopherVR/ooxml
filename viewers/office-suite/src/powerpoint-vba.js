/** VBA is loaded only for a macro-enabled presentation or on a macro shortcut. */
export function presentationVba(host, doc, { locale, readOnly, changed, notice }) {
	let loaded;
	let source = doc.bytes;
	let disposed = false;
	let savedExtension;
	const events = new AbortController();
	const notices = host.ownerDocument.createElement('div');
	const macroFormat = /\.(pptm|ppsm|potm)$/i.test(doc.name);
	const open = () => {
		loaded ??= import('ooxml-ui/vba/product')
			.then(({ ProductVba }) => {
				if (disposed) return null;
				host.prepend(notices);
				const manager = new ProductVba(host, () => ({
					product: 'powerpoint',
					appName: 'Microsoft PowerPoint',
					dialogs: host,
					notices,
					fileName: () => doc.name,
					locale,
					readOnly,
					onChange: changed,
					onNotice: notice,
				}));
				manager.document({ bytes: () => source }, macroFormat);
				return manager;
			})
			.catch((error) => {
				loaded = undefined;
				throw error;
			});
		return loaded;
	};
	host.addEventListener(
		'keydown',
		(event) => {
			if (
				loaded ||
				event.defaultPrevented ||
				!event.altKey ||
				event.ctrlKey ||
				event.metaKey ||
				event.shiftKey ||
				event.repeat ||
				host.hasAttribute('disable-macros')
			)
				return;
			const command = event.key === 'F8' ? 'macros' : event.key === 'F11' ? 'editor' : null;
			if (!command) return;
			event.preventDefault();
			event.stopPropagation();
			void open()
				.then((manager) => manager?.open(command))
				.catch((error) => notice(String(error)));
		},
		{ capture: true, signal: events.signal },
	);
	if (macroFormat) void open().catch((error) => notice(String(error)));
	return {
		async save(viewer) {
			const bytes = await viewer.save(macroFormat || savedExtension === 'pptm' ? 'pptm' : 'pptx');
			const manager = await loaded?.catch(() => null);
			const saved = (await manager?.save(bytes)) ?? bytes;
			savedExtension = manager?.savedExtension;
			return saved;
		},
		savedExtension: () => savedExtension,
		reset(bytes) {
			source = bytes;
			void loaded
				?.then((manager) => manager?.document({ bytes: () => bytes }, macroFormat))
				.catch(() => {});
		},
		dispose() {
			disposed = true;
			events.abort();
			void loaded?.then((manager) => manager?.destroy()).catch(() => {});
			notices.remove();
		},
	};
}
