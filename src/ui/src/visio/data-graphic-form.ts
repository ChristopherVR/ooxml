import type { VisioPage } from 'ooxml-core/visio';
import {
	VISIO_DATA_GRAPHIC_DESIGNS,
	VISIO_DATA_GRAPHIC_POSITIONS,
	visioDataGraphicFields,
	type VisioDataGraphicDesign,
	type VisioDataGraphicItem,
	type VisioDataGraphicKind,
	type VisioDataGraphicPosition,
} from 'ooxml-core/visio/ui';
import { dataGraphicText } from './locales/data-graphic';
import { ribbonLocale } from './ribbon-localize';
import {
	DESIGN_LABELS,
	GRAPHIC_KINDS as KINDS,
	KIND_LABELS,
	POSITION_LABELS,
} from './viewer-data-labels';
import { InsertDialog } from './viewer-insert-dialog';

/** The Data Graphics dialog: the field, how it is shown, where, and its range. */
export class DataGraphicForm {
	readonly #form: InsertDialog;
	#text = dataGraphicText('en');
	constructor(
		private readonly root: ShadowRoot,
		press: (button: string) => void,
	) {
		this.#form = new InsertDialog(
			root,
			'data-graphics-dialog',
			'Data Graphics',
			[
				{ name: 'field', label: 'Data field', choices: true },
				{ name: 'kind', label: 'Display as', choices: true },
				{ name: 'design', label: 'Style', choices: true },
				{ name: 'position', label: 'Position', choices: true },
				{ name: 'min', label: 'Minimum (blank for automatic)', input: 'number' },
				{ name: 'max', label: 'Maximum (blank for automatic)', input: 'number' },
			],
			['Apply', 'Cancel'],
			press,
		);
		this.#select('kind').addEventListener('change', () => this.#designs());
	}
	#select(name: string): HTMLSelectElement {
		return this.#form.fields.get(name) as HTMLSelectElement;
	}
	/** The designs of the chosen kind; Color by Value has none. */
	#designs(chosen = ''): void {
		const kind = this.#select('kind').value;
		const designs: readonly VisioDataGraphicDesign[] =
			kind === 'text' || kind === 'bar' || kind === 'icon' ? VISIO_DATA_GRAPHIC_DESIGNS[kind] : [];
		const select = this.#select('design');
		select.closest('label')!.hidden = !designs.length;
		this.#form.choices('design', designs, chosen || (designs[0] ?? ''), {
			labels: designs.map((design) => this.#text(DESIGN_LABELS[design])),
			none: false,
		});
	}
	/** Shows the form for a new graphic, or filled in with what `item` has. */
	open(page: VisioPage, item: Partial<VisioDataGraphicItem> = {}): void {
		const ribbon = this.root.querySelector('office-ui-ribbon');
		this.#text = dataGraphicText(ribbon ? ribbonLocale(ribbon) : 'en');
		this.#form.translate(this.#text);
		const fields = visioDataGraphicFields(page);
		this.#form.choices(
			'field',
			fields.map((field) => field.name),
			item.field ?? fields[0]!.name,
			{ labels: fields.map((field) => field.label), none: false },
		);
		this.#form.choices('kind', Object.values(KINDS), item.kind ?? 'text', {
			labels: KIND_LABELS.map(this.#text),
			none: false,
		});
		this.#form.choices('position', VISIO_DATA_GRAPHIC_POSITIONS, item.position ?? '', {
			labels: POSITION_LABELS.map(this.#text),
			none: true,
			noneLabel: this.#text('Default'),
		});
		this.#designs(item.design);
		for (const name of ['min', 'max'] as const)
			(this.#form.fields.get(name) as HTMLInputElement).value = String(item[name] ?? '');
		this.#form.error.textContent = '';
		this.#form.dialog.show();
		this.#form.fields.get('field')!.focus();
	}
	get dialog(): InsertDialog['dialog'] {
		return this.#form.dialog;
	}
	/** Says in the dialog why it cannot be applied. */
	refuse(message: string): void {
		this.#form.error.textContent = this.#text(message);
	}
	/** What was chosen, or nothing after telling what is wrong with it. */
	read(): VisioDataGraphicItem | undefined {
		const number = (name: string) => {
			const text = this.#form.value(name).trim();
			return text === '' ? undefined : Number(text);
		};
		const [min, max] = [number('min'), number('max')];
		if ([min, max].some((value) => value !== undefined && !Number.isFinite(value))) {
			this.refuse('Type numbers for the minimum and maximum.');
			return undefined;
		}
		const kind = this.#form.value('kind') as VisioDataGraphicKind;
		const position = this.#form.value('position') as VisioDataGraphicPosition | '';
		const design = this.#form.value('design') as VisioDataGraphicDesign | '';
		return {
			kind,
			field: this.#form.value('field'),
			...(position && kind !== 'color' ? { position } : {}),
			// The first design is what a graphic has without one.
			...(design && this.#select('design').selectedIndex > 0 ? { design } : {}),
			...(min === undefined ? {} : { min }),
			...(max === undefined ? {} : { max }),
		};
	}
}
