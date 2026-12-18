import type { VisioEdit, VisioValidationRuleSet } from 'ooxml-core/visio';
import { canEditDiagram, type ViewerController, type ViewerState } from './controller';
import type { Translate } from './issues-text';

type Apply = (edit: VisioEdit, success: string) => void;
type Item = HTMLElement & { disabled: boolean };

const PREFIX = 'own-rule-set-';
const LISTED = 100;
const MAX_BYTES = 32 * 1024 * 1024;
const nameOf = (set: VisioValidationRuleSet) => set.name || set.nameU || set.id;

/**
 * Process > Check Diagram > Rules to Check, which lists the drawing's own rule sets after the generic
 * ones, and Import Rules From, which copies those of another drawing chosen from this device.
 */
export class OwnRuleSets {
	#shown: string | undefined;
	#t: Translate = (text) => text;
	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly apply: Apply,
		private readonly announce: (message: string) => void,
	) {}
	#input: HTMLInputElement | undefined;
	get #menu(): HTMLElement | null {
		return this.root.querySelector('[data-menu="rules-to-check"]');
	}
	wire(signal: AbortSignal): void {
		// On the root: the ribbon builds the Process tab when it is first shown. Capturing, because
		// the menu keeps its items' events to itself.
		this.root.addEventListener(
			'office-command',
			(event) => {
				const command = (event as CustomEvent<{ command?: string } | null>).detail?.command;
				if (!command?.startsWith(PREFIX) || !(event.target as Element).matches('[command]')) return;
				this.#toggle(command.slice(PREFIX.length));
			},
			{ signal, capture: true },
		);
	}
	/** Import Rules From: asks for the drawing. Its rule sets replace those with the same name. */
	importFrom(): void {
		if (!this.#input) {
			const input = this.root.ownerDocument.createElement('input');
			input.type = 'file';
			input.accept = '.vsdx,.vsdm,.vstx,.vstm';
			input.hidden = true;
			input.dataset.importRules = '';
			input.addEventListener('change', () => {
				const file = input.files?.[0];
				input.value = '';
				if (file) void this.#import(file);
			});
			this.root.append(input);
			this.#input = input;
		}
		this.#input.click();
	}
	async #import(file: File): Promise<void> {
		const source = this.controller.sourceGeneration;
		const values = { file: file.name };
		if (file.size > MAX_BYTES)
			return this.announce(this.#t('{file} is too large to open.', values));
		let bytes: Uint8Array;
		try {
			bytes = new Uint8Array(await file.arrayBuffer());
		} catch {
			return this.announce(this.#t('{file} could not be read.', values));
		}
		// The drawing the rules were meant for was closed or replaced while the file was read.
		if (this.controller.destroyed || this.controller.sourceGeneration !== source) return;
		this.apply(
			{ type: 'import-rule-sets', source: bytes },
			this.#t('Imported the rule sets of {file}.', values),
		);
	}
	#toggle(id: string): void {
		const set = this.controller.state.document?.validation?.ruleSets?.find(
			(item) => item.id === id,
		);
		if (!set) return;
		const enabled = set.enabled === false;
		this.apply(
			{ type: 'enable-rule-set', ruleSetId: id, enabled },
			this.#t(enabled ? 'Check Diagram uses {name}.' : 'Check Diagram no longer uses {name}.', {
				name: nameOf(set),
			}),
		);
	}
	render(state: ViewerState, t: Translate): void {
		this.#t = t;
		const editable = canEditDiagram(state);
		const closed = t('Open the drawing for editing to change its rule sets.');
		const importItem = this.root.querySelector<Item>('[command="import-rules"]');
		if (importItem) {
			importItem.disabled = !editable || state.loading || state.edit.busy;
			importItem.title = editable
				? t('Import Rules From: copy the rule sets of another drawing')
				: closed;
		}
		const menu = this.#menu;
		if (!menu) return;
		// A hidden rule set is one its author keeps out of this list.
		const sets = (state.document?.validation?.ruleSets ?? [])
			.filter((set) => !set.flags?.hidden)
			.slice(0, LISTED);
		const items = () => [...menu.querySelectorAll<Item>(`[command^="${PREFIX}"]`)];
		const shown = JSON.stringify(sets.map((set) => [set.id, nameOf(set)]));
		if (shown !== this.#shown || items().length !== sets.length) {
			this.#shown = shown;
			for (const item of items()) item.remove();
			for (const set of sets) {
				const item = this.root.ownerDocument.createElement('office-ui-menu-item') as Item;
				item.setAttribute('command', PREFIX + set.id);
				item.setAttribute('label', nameOf(set));
				// The drawing's own wording: never translated.
				item.dataset.userText = '';
				menu.append(item);
			}
		}
		const entries = items();
		sets.forEach((set, index) => {
			const item = entries[index]!;
			item.setAttribute('checked', String(set.enabled !== false));
			item.disabled = !editable || state.loading || state.edit.busy;
			item.title = editable ? nameOf(set) : closed;
		});
	}
}
