import type { ReadVbaProjectOptions, VbaProjectRead } from 'ooxml-core/vba';
import { VBA_PRODUCT_COMMAND, type VbaProductCommand } from './commands';
import type { VbaDocumentSession, VbaDocumentSessionOptions } from './session';

export { VBA_PRODUCT_COMMAND, requestVbaCommand, type VbaProductCommand } from './commands';

type Source = (
	| {
			readonly bytes: () => Promise<Uint8Array | ArrayBuffer> | Uint8Array | ArrayBuffer;
	  }
	| {
			readonly read: () => Promise<VbaProjectRead>;
	  }
) & {
	readonly options?: ReadVbaProjectOptions;
	readonly suspicious?: boolean;
};

/** A small product entry point. The macro editor, project codec and runner load on demand. */
export class ProductVba {
	#source: Source | undefined;
	#session: Promise<VbaDocumentSession | null> | undefined;
	#active: VbaDocumentSession | undefined;
	#generation = 0;
	#savedExtension: string | undefined;
	readonly #events = new AbortController();
	readonly #observer?: MutationObserver;

	constructor(
		readonly element: HTMLElement,
		private readonly options: () => VbaDocumentSessionOptions | null,
	) {
		const signal = this.#events.signal;
		element.addEventListener(
			VBA_PRODUCT_COMMAND,
			(event) => {
				const command = (event as CustomEvent<unknown>).detail;
				if (command === 'macros' || command === 'editor' || command === 'security') {
					event.stopPropagation();
					void this.open(command);
				}
			},
			{ signal },
		);
		element.addEventListener(
			'keydown',
			(event) => {
				if (
					event.defaultPrevented ||
					!event.altKey ||
					event.ctrlKey ||
					event.metaKey ||
					event.shiftKey ||
					event.repeat ||
					!this.enabled
				)
					return;
				const command = event.key === 'F8' ? 'macros' : event.key === 'F11' ? 'editor' : null;
				if (!command) return;
				event.preventDefault();
				event.stopPropagation();
				void this.open(command);
			},
			{ capture: true, signal },
		);
		if (typeof MutationObserver !== 'undefined') {
			this.#observer = new MutationObserver(() => {
				if (element.hasAttribute('disable-macros')) this.dispose();
				else this.mount();
			});
			this.#observer.observe(element, { attributes: true, attributeFilter: ['disable-macros'] });
		}
	}

	get enabled(): boolean {
		return (
			!this.#events.signal.aborted &&
			this.element.isConnected &&
			!this.element.hasAttribute('disable-macros')
		);
	}

	/** Replacing the document always discards its consent and stops its worker. */
	document(source?: Source, showTrust = false): void {
		this.dispose();
		this.#savedExtension = undefined;
		this.#source = source;
		if (showTrust) this.mount();
	}

	mount(): void {
		if (this.enabled && this.#source) void this.#ensure();
	}

	#ensure(): Promise<VbaDocumentSession | null> {
		const options = this.options();
		if (!this.enabled || !options) return Promise.resolve(null);
		const generation = this.#generation;
		const source = this.#source;
		this.#session ??= (async () => {
			let session: VbaDocumentSession | undefined;
			try {
				const { VbaDocumentSession } = await import('./session');
				if (generation !== this.#generation || !this.enabled) return null;
				session = new VbaDocumentSession(options);
				this.#active = session;
				if (source?.suspicious) session.block();
				else if (source && 'read' in source) await session.loadResult(source.read);
				else if (source) {
					const bytes = await source.bytes();
					if (generation === this.#generation) await session.load(bytes, source.options);
				}
				if (generation === this.#generation && this.enabled) return session;
			} catch (error) {
				if (generation === this.#generation)
					options.onNotice(error instanceof Error ? error.message : String(error));
			}
			session?.dispose();
			return null;
		})();
		return this.#session;
	}

	async open(command: VbaProductCommand): Promise<void> {
		const session = await this.#ensure();
		if (!session || session !== this.#active || !this.enabled) return;
		if (command === 'macros') session.openMacros();
		else if (command === 'editor') session.openEditor();
		else session.macroSecurity();
	}

	async save(bytes: Uint8Array, recovery = false): Promise<Uint8Array> {
		const generation = this.#generation;
		const session = await this.#session;
		if (!session || session !== this.#active || !this.enabled) return bytes;
		const result = await session.save(bytes, this.#source?.options, recovery);
		if (!recovery && generation === this.#generation) this.#savedExtension = result.extension;
		return result.bytes;
	}

	get savedExtension(): string | undefined {
		return this.enabled ? this.#savedExtension : undefined;
	}

	get hasProjectChanges(): boolean {
		return this.#active?.hasProjectChanges === true;
	}

	async preparePresentationSave(macroEnabled: boolean, recovery: boolean) {
		const generation = this.#generation;
		const session = await this.#session;
		if (!session || !this.enabled || generation !== this.#generation) return undefined;
		const bytes = await session.preparePresentationSave(macroEnabled, recovery);
		if (generation !== this.#generation || !this.enabled)
			throw new Error('The presentation changed while saving its VBA project.');
		return bytes;
	}

	dispose(): void {
		this.#generation++;
		this.#session = undefined;
		this.#active?.dispose();
		this.#active = undefined;
	}

	destroy(): void {
		this.#events.abort();
		this.#observer?.disconnect();
		this.#source = undefined;
		this.dispose();
	}
}

type PresentationVbaOptions = Omit<
	VbaDocumentSessionOptions,
	'product' | 'appName' | 'dialogs' | 'notices'
>;

type PresentationVbaSource = {
	readonly bytes: Uint8Array | ArrayBuffer;
	readonly macroEnabled: boolean;
	readonly suspicious?: boolean;
};

/** Hosts the same VBA session in the suite and in a PowerPoint binding. */
export function createPresentationVba(host: HTMLElement, options: PresentationVbaOptions) {
	const notices = host.ownerDocument.createElement('div');
	host.setAttribute('data-office-vba', '');
	host.prepend(notices);
	const product = new ProductVba(host, () => ({
		...options,
		product: 'powerpoint',
		appName: 'Microsoft PowerPoint',
		dialogs: host,
		notices,
	}));
	let macroEnabled = false;
	const savedExtension = () => product.savedExtension ?? (macroEnabled ? 'pptm' : undefined);
	return {
		document(source?: PresentationVbaSource) {
			macroEnabled = source?.macroEnabled ?? false;
			product.document(
				source && {
					bytes: () => source.bytes,
					options: { mainPart: 'ppt/presentation.xml' },
					suspicious: source.suspicious ?? false,
				},
				macroEnabled || source?.suspicious === true,
			);
		},
		async save(serialize: (format: 'pptx' | 'pptm') => Promise<Uint8Array>) {
			return product.save(await serialize(savedExtension() === 'pptm' ? 'pptm' : 'pptx'));
		},
		saveMacroCopy: (bytes: Uint8Array) => product.save(bytes),
		savedExtension,
		dispose() {
			product.destroy();
			notices.remove();
			host.removeAttribute('data-office-vba');
		},
	};
}
