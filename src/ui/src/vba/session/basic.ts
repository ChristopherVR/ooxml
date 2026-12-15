import type { BasicDocumentKind } from 'ooxml-core/vba';
import {
	inspectBasicVbaProject,
	listOpenDocumentBasicModules,
	type BasicVbaProject,
} from 'ooxml-core/vba/run';
import type { OfficeUiVbaBasicPicker } from '../basic-picker';
import type { VbaUiStrings } from '../strings/index';

export type BasicBytes = () => Uint8Array | ArrayBuffer | Promise<Uint8Array | ArrayBuffer>;

/** Keep one immutable package snapshot per document. Disposing the session
 * also invalidates any outstanding catalog read or source inspection. */
export class BasicSelection {
	#picker: OfficeUiVbaBasicPicker | undefined;
	#reading = false;
	#disposed = false;
	#snapshot: Uint8Array | undefined;
	#entries?: Awaited<ReturnType<typeof listOpenDocumentBasicModules>>;
	project?: BasicVbaProject;
	constructor(
		readonly kind: BasicDocumentKind,
		readonly source: BasicBytes,
	) {}

	async open(
		host: HTMLElement | ShadowRoot,
		locale: string,
		strings: VbaUiStrings,
		notice: (message: string) => void,
		picked: (project: BasicVbaProject) => void,
	) {
		if (this.#disposed || this.#reading || this.#picker) return;
		this.#reading = true;
		try {
			if (!this.#snapshot) {
				const source = await this.source();
				if (this.#disposed) return;
				this.#snapshot =
					source instanceof Uint8Array ? Uint8Array.from(source) : new Uint8Array(source.slice(0));
			}
			const bytes = this.#snapshot;
			const entries = (this.#entries ??= await listOpenDocumentBasicModules(bytes, this.kind));
			if (this.#disposed) return;
			if (!entries.length) {
				notice(strings.basicEmpty);
				return;
			}
			const dialog = host.ownerDocument.createElement(
				'office-ui-vba-basic-picker',
			) as OfficeUiVbaBasicPicker;
			this.#picker = dialog;
			dialog.entries = entries;
			dialog.locale = locale;
			dialog.selection = new Set(
				entries.filter((e) => this.project?.module(e.name)?.library === e.library),
			);
			dialog.cancel = () => {
				if (this.#picker !== dialog) return;
				this.#picker = undefined;
				dialog.remove();
			};
			dialog.choose = async (selection) => {
				if (dialog.busy || !selection.length || this.#picker !== dialog) return;
				dialog.busy = true;
				let selected;
				try {
					selected = await inspectBasicVbaProject(bytes, this.kind, selection);
				} catch {
					dialog.unavailable = true;
					dialog.busy = false;
					return;
				}
				if (this.#picker !== dialog || this.#disposed || !dialog.isConnected) return;
				dialog.cancel?.();
				picked(selected);
			};
			host.append(dialog);
		} catch {
			if (!this.#disposed) notice(strings.basicUnavailable);
		} finally {
			this.#reading = false;
		}
	}

	dispose() {
		this.#disposed = true;
		this.#picker?.cancel?.();
		this.#snapshot = undefined;
	}
}
