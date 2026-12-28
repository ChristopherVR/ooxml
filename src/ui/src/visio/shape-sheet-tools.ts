import {
	listVisioStoredSheets,
	VISIO_SHEET_ROW_SECTIONS,
	type VisioSheetRowSection,
	type VisioShapeSheetTarget,
	type VisioShapeSheetTrace,
} from 'ooxml-core/visio';
import type { ShapeSheetTranslate } from './locales/shape-sheet';

/** The titles the window shows these sections under. */
const TITLES: Readonly<Record<VisioSheetRowSection, string>> = {
	User: 'User-defined Cells',
	Property: 'Shape Data',
	Scratch: 'Scratch',
	Actions: 'Actions',
	Hyperlink: 'Hyperlinks',
	Controls: 'Controls',
	Connections: 'Connection Points',
};
const NUMBERED: readonly VisioSheetRowSection[] = ['Scratch', 'Connections'];
const SHAPE_ONLY: readonly VisioSheetRowSection[] = ['Controls', 'Connections'];

/** What the tools ask of the window they stand in. */
export interface ShapeSheetToolsHost {
	addRow(section: VisioSheetRowSection, name: string | undefined): void;
	deleteRow(cell: string): void;
	/** Trace the cell and show it in the sheet; undefined when there is none to trace. */
	trace(cell: string): Promise<VisioShapeSheetTrace | undefined>;
	go(cell: string): void;
	show(target: VisioShapeSheetTarget, name: string): void;
	bytes(): Uint8Array;
	/** An error of the tools, in the reader's language. */
	problem(error: unknown): void;
}

/** The tools of the ShapeSheet window: rows, tracing, and the sheets of styles and masters. */
export class ShapeSheetTools {
	readonly element: HTMLElement;
	readonly #section: HTMLSelectElement;
	readonly #name: HTMLInputElement;
	readonly #add: HTMLButtonElement;
	readonly #delete: HTMLButtonElement;
	readonly #trace: HTMLButtonElement;
	readonly #result: HTMLElement;
	readonly #others: HTMLDetailsElement;
	readonly #sheets: HTMLSelectElement;
	readonly #show: HTMLButtonElement;
	readonly #rows: HTMLElement;
	#t: ShapeSheetTranslate = (text) => text;
	#cell: string | undefined;
	#editable = false;
	#traced = 0;
	#listed = 0;

	constructor(
		private readonly doc: Document,
		private readonly host: ShapeSheetToolsHost,
	) {
		const make = <Name extends keyof HTMLElementTagNameMap>(name: Name, className: string) => {
			const node = doc.createElement(name);
			node.className = className;
			return node;
		};
		const button = (action: () => void) => {
			const node = doc.createElement('button');
			node.type = 'button';
			node.addEventListener('click', action);
			return node;
		};
		this.element = make('div', 'shape-sheet-tools');
		this.#rows = make('div', 'shape-sheet-line');
		this.#section = doc.createElement('select');
		for (const section of VISIO_SHEET_ROW_SECTIONS) {
			const option = doc.createElement('option');
			option.value = section;
			this.#section.append(option);
		}
		this.#name = doc.createElement('input');
		this.#name.type = 'text';
		this.#name.maxLength = 64;
		this.#name.spellcheck = false;
		this.#name.autocomplete = 'off';
		this.#add = button(() => this.#insert());
		this.#section.addEventListener('change', () => this.#update());
		this.#name.addEventListener('keydown', (event) => {
			if (event.key === 'Enter') this.#insert();
		});
		this.#rows.append(this.#section, this.#name, this.#add);
		const cell = make('div', 'shape-sheet-line');
		this.#delete = button(() => this.#cell !== undefined && this.host.deleteRow(this.#cell));
		this.#trace = button(() => void this.#follow());
		cell.append(this.#trace, this.#delete);
		this.#result = make('div', 'shape-sheet-trace');
		this.#result.setAttribute('role', 'status');
		this.#others = make('details', 'shape-sheet-others');
		this.#sheets = doc.createElement('select');
		this.#sheets.size = 6;
		this.#show = button(() => this.#open());
		this.#sheets.addEventListener('dblclick', () => this.#open());
		this.#sheets.addEventListener('change', () => this.#update());
		this.#sheets.addEventListener('keydown', (event) => {
			if (event.key === 'Enter') this.#open();
		});
		this.#others.append(doc.createElement('summary'), this.#sheets, this.#show);
		this.#others.addEventListener('toggle', () => {
			if (this.#others.open) void this.#list();
		});
		this.element.append(this.#rows, cell, this.#result, this.#others);
	}
	/** Follow the sheet shown: its language, whether it can be edited and whether it is a shape's. */
	render(t: ShapeSheetTranslate, editable: boolean, target: VisioShapeSheetTarget): void {
		this.#t = t;
		this.#editable = editable;
		this.#rows.hidden = !editable;
		this.#delete.hidden = !editable;
		const shape = 'shapeId' in target && 'pageId' in target;
		for (const option of this.#section.options) {
			const section = option.value as VisioSheetRowSection;
			option.textContent = t(TITLES[section]);
			option.disabled = option.hidden = !shape && SHAPE_ONLY.includes(section);
			if (option.disabled && option.selected) this.#section.selectedIndex = 0;
		}
		this.#section.setAttribute('aria-label', t('Section of the new row'));
		this.#name.setAttribute('aria-label', t('Name of the new row'));
		this.#name.placeholder = t('Name (optional)');
		this.#add.textContent = t('Add row');
		this.#delete.textContent = t('Delete row');
		this.#trace.textContent = t('Trace cell');
		this.#others.querySelector('summary')!.textContent = t('Styles and masters');
		this.#sheets.setAttribute('aria-label', t('Styles and masters'));
		this.#show.textContent = t('Show');
		this.#update();
	}
	/** The cell the buttons work on: the one the reader was in last. */
	select(cell: string | undefined): void {
		this.#cell = cell;
		this.#update();
	}
	/** The sheet changed: what was traced may no longer hold. */
	clear(): void {
		this.#traced++;
		this.#result.replaceChildren();
	}
	/** Another drawing or another edit: the list is read again when it is opened. */
	forget(): void {
		this.#listed++;
		this.#others.open = false;
		this.#sheets.replaceChildren();
	}
	#update(): void {
		this.#name.disabled = NUMBERED.includes(this.#section.value as VisioSheetRowSection);
		this.#trace.disabled = this.#cell === undefined;
		this.#delete.disabled = this.#cell === undefined || !this.#editable;
		this.#show.disabled = this.#sheets.selectedIndex < 0;
	}
	#insert(): void {
		const name = this.#name.disabled ? '' : this.#name.value.trim();
		this.host.addRow(this.#section.value as VisioSheetRowSection, name || undefined);
		this.#name.value = '';
	}
	async #follow(): Promise<void> {
		const cell = this.#cell;
		if (cell === undefined) return;
		const request = ++this.#traced;
		try {
			const trace = await this.host.trace(cell);
			if (trace && request === this.#traced) this.#draw(cell, trace);
		} catch (error) {
			this.host.problem(error);
		}
	}
	#draw(cell: string, { precedents, dependents, partial }: VisioShapeSheetTrace): void {
		const t = this.#t;
		const line = (label: string, cells: readonly { reference: string; inside: boolean }[]) => {
			const node = this.doc.createElement('p');
			node.append(`${label} `);
			if (!cells.length) node.append(t('none'));
			cells.slice(0, 100).forEach(({ reference, inside }, index) => {
				if (index) node.append(' ');
				const item = this.doc.createElement(inside ? 'button' : 'span');
				item.textContent = reference;
				if (item instanceof HTMLButtonElement) {
					item.type = 'button';
					item.addEventListener('click', () => this.host.go(reference));
				}
				node.append(item);
			});
			if (cells.length > 100) node.append(` (+${cells.length - 100})`);
			return node;
		};
		this.#result.replaceChildren(
			line(t('{cell} reads:', { cell }), precedents),
			line(
				t('Read in this sheet by:'),
				dependents.map((reference) => ({ reference, inside: true })),
			),
		);
		if (!partial) return;
		const note = this.doc.createElement('p');
		note.textContent = t('Some formulas may read more cells than they name.');
		this.#result.append(note);
	}
	async #list(): Promise<void> {
		if (this.#sheets.options.length) return;
		const request = ++this.#listed;
		try {
			const { styles, masters } = await listVisioStoredSheets(this.host.bytes());
			if (request !== this.#listed) return;
			const option = (name: string, target: VisioShapeSheetTarget) => {
				const node = this.doc.createElement('option');
				node.textContent = name;
				node.value = JSON.stringify(target);
				return node;
			};
			const group = (label: string, options: HTMLOptionElement[]) => {
				const node = this.doc.createElement('optgroup');
				node.label = label;
				node.append(...options);
				return options.length ? [node] : [];
			};
			this.#sheets.replaceChildren(
				...group(
					this.#t('Styles'),
					styles.map(({ id, name }) => option(name, { styleId: id })),
				),
				...masters.flatMap((master) =>
					group(master.name, [
						option(this.#t('Page of the master'), { masterId: master.id }),
						...master.shapes.map(({ id, name }) =>
							option(name, { masterId: master.id, shapeId: id }),
						),
					]),
				),
			);
			this.#update();
		} catch (error) {
			this.host.problem(error);
		}
	}
	#open(): void {
		const option = this.#sheets.selectedOptions[0];
		if (!option) return;
		const group = option.parentElement instanceof HTMLOptGroupElement ? option.parentElement : null;
		const target = JSON.parse(option.value) as VisioShapeSheetTarget;
		const name = 'masterId' in target ? `${group?.label}, ${option.text}` : option.text;
		this.host.show(target, name);
	}
}
