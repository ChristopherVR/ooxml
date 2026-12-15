import { html, nothing } from 'lit';
import type { BasicModuleSelection } from 'ooxml-core/vba/run';
import { OfficeElement, controlStyles, definer, defineDialog } from '../controls';
import { vbaUiStrings } from './strings/index';
import css from './basic-picker.css?raw';

type Entry = Required<BasicModuleSelection>;

/** No entry in an imported package is selected implicitly. The application
 * reads source only after a choice, and asks separately for permission to run. */
export class OfficeUiVbaBasicPicker extends OfficeElement {
	static override styles = controlStyles(css);
	static override properties = {
		entries: { attribute: false },
		selection: { attribute: false },
		locale: { type: String },
		busy: { type: Boolean },
		unavailable: { type: Boolean },
	};
	declare entries: readonly Entry[];
	declare selection: ReadonlySet<Entry>;
	declare locale: string;
	declare busy: boolean;
	declare unavailable: boolean;
	choose?: (selection: readonly Entry[]) => void;
	cancel?: () => void;

	constructor() {
		super();
		this.entries = [];
		this.selection = new Set();
		this.locale = '';
		this.busy = false;
		this.unavailable = false;
	}

	override connectedCallback() {
		defineDialog(this.ownerDocument.defaultView?.customElements);
		super.connectedCallback();
	}

	#toggle(entry: Entry) {
		if (this.busy) return;
		const items = new Set(this.selection);
		if (!items.delete(entry)) items.add(entry);
		this.selection = items;
		this.unavailable = false;
	}

	protected override render() {
		const s = vbaUiStrings(this.locale);
		return html`<office-ui-dialog
			open
			.heading=${s.basicTitle}
			.closeLabel=${s.close}
			@office-dialog-close=${() => this.cancel?.()}
		>
			<p>${s.basicIntro}</p>
			<div class="entries" role="group" aria-label=${s.basicTitle}>
				${this.entries.map(
					(entry) =>
						html`<label>
							<input
								type="checkbox"
								.checked=${this.selection.has(entry)}
								?disabled=${this.busy}
								@change=${() => this.#toggle(entry)}
							/>
							<bdi>${entry.library}.${entry.name}</bdi>
						</label>`,
				)}
			</div>
			${this.unavailable ? html`<p role="alert">${s.basicUnavailable}</p>` : nothing}
			<div slot="footer" class="actions">
				<button type="button" @click=${() => this.cancel?.()}>${s.cancel}</button>
				<button
					type="button"
					class="primary"
					?disabled=${!this.selection.size || this.busy}
					@click=${() => this.choose?.(this.entries.filter((entry) => this.selection.has(entry)))}
					>${s.basicNext}</button
				>
			</div>
		</office-ui-dialog>`;
	}
}

export const defineVbaBasicPicker = definer(
	'office-ui-vba-basic-picker',
	() => OfficeUiVbaBasicPicker,
);
