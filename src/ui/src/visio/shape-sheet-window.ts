import {
	type VisioShape,
	type VisioShapeSheet,
	type VisioShapeSheetCell,
	type VisioShapeSheetSection,
	type VisioShapeSheetTarget,
	type VisioShapeSheetTrace,
	type VisioSheetRowSection,
	readVisioShapeSheet,
	traceVisioShapeSheet,
	type VisioEdit,
} from 'ooxml-core/visio';
import { editErrorMessage } from 'ooxml-core/visio/ui';
import { canEditDiagram, type ViewerController, type ViewerState } from './controller';
import { shapeSheetText, type ShapeSheetTranslate } from './locales/shape-sheet';
import { translateRibbonText, type VisioLocale } from './ribbon-locale';
import { ribbonLocale } from './ribbon-localize';
import { ShapeSheetTools } from './shape-sheet-tools';
import css from './styles/shape-sheet.css?raw';

type Run = (action: () => Promise<void>, success: string) => void;
/** Sections open by themselves until this many cells are drawn; the rest open on demand. */
const OPEN_CELLS = 400;

const sectionKey = (section: VisioShapeSheetSection, index: number) =>
	`${section.title}:${section.number ?? index}`;
const cellCount = (section: VisioShapeSheetSection) =>
	section.rows.reduce((sum, row) => sum + row.cells.length, section.cells.length);

/**
 * The ShapeSheet window: every section of a sheet with its formulas or values. The cells of a shape,
 * also one in a group, of the page and of the drawing can be typed over, and rows added; the core
 * writer refuses what it cannot store and the reason shows here. Styles and masters are read only.
 */
export class ShapeSheetWindow {
	readonly host: HTMLElement;
	readonly #style: HTMLStyleElement;
	readonly #title: HTMLSpanElement;
	readonly #close: HTMLButtonElement;
	readonly #view: HTMLSelectElement;
	readonly #message: HTMLParagraphElement;
	readonly #body: HTMLDivElement;
	readonly #tools: ShapeSheetTools;
	#target: VisioShapeSheetTarget | undefined;
	#sheet: VisioShapeSheet | undefined;
	/** What a list called the style or master sheet that is shown. */
	#label = '';
	/** The cells before a row was added: the first new one gets the keyboard. */
	#before: ReadonlySet<string> | undefined;
	#document: unknown;
	/** The drawing and the shape in it that the window is about: both can hand their ids on. */
	#loaded = { drawing: 0, key: undefined as string | undefined };
	#editable = false;
	#locale: VisioLocale = 'en';
	#request = 0;
	#drawing = false;
	#marks: (cell: string) => string = () => '';
	/** Sections the reader opened or closed, by key. */
	readonly #toggled = new Map<string, boolean>();

	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly run: Run,
	) {
		const doc = root.ownerDocument;
		this.#style = doc.createElement('style');
		this.#style.textContent = css;
		this.host = doc.createElement('aside');
		this.host.className = 'review-pane shape-sheet-pane';
		this.host.hidden = true;
		const heading = doc.createElement('div');
		heading.className = 'pane-heading';
		this.#title = doc.createElement('span');
		this.#close = doc.createElement('button');
		this.#close.type = 'button';
		this.#close.className = 'pane-close';
		this.#close.textContent = '×';
		heading.append(this.#title, this.#close);
		this.#view = doc.createElement('select');
		this.#view.className = 'shape-sheet-view';
		for (const value of ['formulas', 'values']) {
			const option = doc.createElement('option');
			option.value = value;
			this.#view.append(option);
		}
		this.#message = doc.createElement('p');
		this.#message.className = 'shape-sheet-message';
		this.#message.setAttribute('role', 'status');
		this.#body = doc.createElement('div');
		this.#body.className = 'shape-sheet-sections';
		this.#tools = new ShapeSheetTools(doc, {
			addRow: (section, name) =>
				this.#editRow({ type: 'insert-sheet-row', section, ...(name && { name }) }, 'Added a row.'),
			deleteRow: (cell) => this.#editRow({ type: 'delete-sheet-row', cell }, 'Deleted the row.'),
			trace: (cell) => this.#trace(cell),
			go: (cell) => this.#go(cell),
			show: (target, name) => void this.open(target, name),
			bytes: () => this.controller.exportVsdx().bytes,
			problem: (error) => {
				this.#message.textContent = this.#reason(error);
			},
		});
		this.#body.addEventListener('focusin', (event) => {
			if (event.target instanceof HTMLInputElement) this.#tools.select(event.target.dataset.cell);
		});
		this.host.append(heading, this.#view, this.#tools.element, this.#message, this.#body);
		root.append(this.#style);
		(root.querySelector('.workspace') ?? root).append(this.host);
		this.#close.addEventListener('click', () => this.close());
		this.#view.addEventListener('change', () => this.#draw());
		this.host.addEventListener('keydown', (event) => {
			// Typing in a cell never reaches the drawing's shortcuts.
			event.stopPropagation();
			const typing = event.target instanceof HTMLInputElement && event.target.dataset.cell;
			if (event.key === 'Escape' && !typing) this.close();
		});
	}
	get #t(): ShapeSheetTranslate {
		return shapeSheetText(this.#locale);
	}
	async open(target: VisioShapeSheetTarget, label = ''): Promise<void> {
		this.#target = target;
		this.#label = label;
		this.#before = undefined;
		this.#tools.select(undefined);
		this.#tools.forget();
		this.#toggled.clear();
		this.host.hidden = false;
		this.#sheet = undefined;
		this.#loaded = { drawing: this.controller.loadGeneration, key: this.#key() };
		await this.#load();
		if (!this.host.hidden) this.#view.focus();
	}
	close(): void {
		const focused = this.host.contains(this.root.activeElement);
		this.host.hidden = true;
		this.#target = undefined;
		this.#sheet = undefined;
		this.#request++;
		this.#body.replaceChildren();
		if (focused) this.root.querySelector<HTMLElement>('.viewport')?.focus({ preventScroll: true });
	}
	dispose(): void {
		this.close();
		this.host.remove();
		this.#style.remove();
	}
	/** Follows the drawing: another drawing closes the window, an edit reads the sheet again. */
	render(state: ViewerState): void {
		if (this.host.hidden || state.loading || state.edit.busy) return;
		if (!this.#follow()) return this.close();
		const locale = this.#ribbonLocale();
		const editable = this.#canEdit(state);
		if (!state.document || !state.edit.sourceAvailable || this.#replaced()) return this.close();
		if (state.document !== this.#document) void this.#load();
		else if (editable !== this.#editable || locale !== this.#locale) {
			this.#editable = editable;
			this.#locale = locale;
			this.#draw();
		}
	}
	/** Follows the shape to its new number in a version with the changes of others. */
	#follow(): boolean {
		const { renames } = this.controller;
		if (!renames || !this.#target || !('pageId' in this.#target)) return true;
		const now = renames(this.#target);
		if (now) this.#target = { ...this.#target, ...now };
		return !!now;
	}
	/** What a collaborator cannot give to another shape, unlike the shape's id. */
	#key(): string | undefined {
		const target = this.#target;
		return target && 'pageId' in target && 'shapeId' in target
			? this.controller.shapeKey(target.pageId, target.shapeId)
			: undefined;
	}
	/** Whether another drawing, or another shape under the same id, took the place of what is shown. */
	#replaced(): boolean {
		const { drawing, key } = this.#loaded;
		const now = this.#key();
		if (drawing !== this.controller.loadGeneration) return true;
		if (key !== undefined && now !== undefined) return key !== now;
		// Sharing began, or the shape was sent to the others, since the window opened.
		this.#loaded.key = now ?? key;
		return false;
	}
	#ribbonLocale(): VisioLocale {
		const ribbon = this.root.querySelector('office-ui-ribbon');
		return ribbon ? ribbonLocale(ribbon) : 'en';
	}
	#canEdit(state: ViewerState): boolean {
		const target = this.#target;
		if (!target || !canEditDiagram(state)) return false;
		if ('document' in target) return true;
		if (!('pageId' in target)) return false;
		// A part of a stencil shape that the page does not mention has no number of its own.
		if ('shapeId' in target) return /^[1-9]\d*$/.test(target.shapeId) && !!this.#shape(state);
		return !!state.document?.pages.some((page) => page.id === target.pageId);
	}
	/** The shape shown, on the page or in a group. */
	#shape(state: ViewerState): VisioShape | undefined {
		const target = this.#target;
		if (!target || !('pageId' in target && 'shapeId' in target)) return undefined;
		const pending = [
			...(state.document?.pages.find((page) => page.id === target.pageId)?.shapes ?? []),
		];
		for (const shape of pending) {
			if (shape.id === target.shapeId) return shape;
			pending.push(...shape.children);
		}
		return undefined;
	}
	async #load(): Promise<void> {
		const target = this.#target;
		if (!target) return;
		const request = ++this.#request;
		const { state } = this.controller;
		this.#document = state.document;
		this.#editable = this.#canEdit(state);
		this.#locale = this.#ribbonLocale();
		this.#message.textContent = this.#sheet ? '' : this.#t('Reading the ShapeSheet…');
		let sheet: VisioShapeSheet | undefined;
		let problem = '';
		try {
			sheet = await readVisioShapeSheet(this.controller.exportVsdx().bytes, target);
		} catch (error) {
			problem = this.#t('The ShapeSheet cannot be shown: {reason}', {
				reason: this.#reason(error),
			});
		}
		if (request !== this.#request) return;
		if (this.#replaced()) return this.close();
		this.#sheet = sheet;
		this.#draw();
		if (problem) this.#message.textContent = problem;
	}
	#name(): string {
		const target = this.#target;
		if (!target || 'document' in target) return this.#t('Document');
		if (!('pageId' in target)) return this.#label;
		const { state } = this.controller;
		if (!('shapeId' in target))
			return state.document?.pages.find((page) => page.id === target.pageId)?.name ?? target.pageId;
		const shape = this.#shape(state);
		return shape ? `${shape.name || 'Sheet'} (${shape.id})` : `Sheet.${target.shapeId}`;
	}
	#draw(): void {
		const t = this.#t;
		const active = this.root.activeElement as HTMLElement | null;
		const focused = this.host.contains(active) ? active?.dataset.cell : undefined;
		// Text being typed outlives a change of the drawing: `defaultValue` is what the cell showed.
		const typed =
			focused !== undefined &&
			active instanceof HTMLInputElement &&
			!active.readOnly &&
			active.value !== active.defaultValue
				? { value: active.value, selection: [active.selectionStart, active.selectionEnd] as const }
				: undefined;
		const section = typed && active?.closest('details')?.dataset.section;
		if (section !== undefined) this.#toggled.set(section, true);
		const scroll = this.host.scrollTop;
		this.host.setAttribute('aria-label', t('ShapeSheet'));
		this.#title.textContent = `${t('ShapeSheet')}: ${this.#name()}`;
		this.#close.setAttribute('aria-label', t('Close the ShapeSheet window'));
		this.#view.setAttribute('aria-label', t('Show in cells'));
		this.#view.options[0]!.textContent = t('Formulas');
		this.#view.options[1]!.textContent = t('Values');
		this.#message.textContent = !this.#sheet
			? ''
			: this.#editable
				? t('Type a formula, a value with its unit or text in quotes, then press Enter.')
				: this.#target &&
					  'pageId' in this.#target &&
					  'shapeId' in this.#target &&
					  this.controller.state.canEdit
					? t('Read only: this part of a stencil shape has no cells of its own on the page.')
					: t('Read only.');
		this.#tools.clear();
		this.#marks = () => '';
		if (this.#target) this.#tools.render(t, this.#editable && !!this.#sheet, this.#target);
		let budget = OPEN_CELLS;
		this.#drawing = true;
		this.#body.replaceChildren(
			...(this.#sheet?.sections ?? []).map((section, index) => {
				const count = cellCount(section);
				const open = this.#toggled.get(sectionKey(section, index)) ?? count <= budget;
				if (open) budget -= Math.min(count, budget);
				return this.#section(section, sectionKey(section, index), open);
			}),
		);
		this.#drawing = false;
		this.host.scrollTop = scroll;
		if (this.#sheet && this.#before) {
			const before = this.#before;
			this.#before = undefined;
			const added = this.#references().find((reference) => !before.has(reference));
			if (added) return this.#go(added);
		}
		const input = focused === undefined ? undefined : this.#input(focused);
		input?.focus();
		if (!input || !typed || input.readOnly) return;
		input.value = typed.value;
		input.setSelectionRange(...typed.selection);
	}
	#input(reference: string): HTMLInputElement | undefined {
		return [...this.#body.querySelectorAll('input')].find(
			(input) => input.dataset.cell === reference,
		);
	}
	#section(section: VisioShapeSheetSection, key: string, open: boolean): HTMLDetailsElement {
		const doc = this.host.ownerDocument;
		const details = doc.createElement('details');
		const summary = doc.createElement('summary');
		const title = this.#t(section.title);
		summary.textContent = section.number === undefined ? title : `${title} ${section.number}`;
		details.append(summary);
		// The cells of a closed section are built when it opens.
		const fill = () => {
			if (details.childElementCount === 1) details.append(this.#table(section, summary));
		};
		details.dataset.section = key;
		details.open = open;
		if (open) fill();
		summary.addEventListener('click', () => {
			this.#toggled.set(key, !details.open);
			if (!details.open) fill();
		});
		return details;
	}
	#table(section: VisioShapeSheetSection, summary: HTMLElement): HTMLTableElement {
		const doc = this.host.ownerDocument;
		const table = doc.createElement('table');
		table.setAttribute('aria-label', summary.textContent ?? '');
		const body = doc.createElement('tbody');
		body.append(...section.cells.map((cell) => this.#cell(cell)));
		table.append(body);
		for (const row of section.rows) {
			const group = doc.createElement('tbody');
			const line = doc.createElement('tr');
			const heading = doc.createElement('th');
			heading.colSpan = 2;
			heading.scope = 'rowgroup';
			heading.textContent = [row.label, row.type].filter(Boolean).join(' · ');
			line.append(heading);
			group.append(line, ...row.cells.map((cell) => this.#cell(cell)));
			table.append(group);
		}
		return table;
	}
	#cell(cell: VisioShapeSheetCell): HTMLTableRowElement {
		const doc = this.host.ownerDocument;
		const line = doc.createElement('tr');
		const name = doc.createElement('th');
		name.scope = 'row';
		name.textContent = cell.reference;
		const data = doc.createElement('td');
		const input = doc.createElement('input');
		const formulas = this.#view.value !== 'values';
		const shown = formulas ? cell.formula : cell.value;
		input.type = 'text';
		input.spellcheck = false;
		input.autocomplete = 'off';
		input.maxLength = 4096;
		input.dataset.cell = cell.reference;
		input.defaultValue = shown;
		input.title = shown;
		input.readOnly = !formulas || !this.#editable;
		input.setAttribute('aria-label', cell.reference);
		// Local cells are blue in Visio, inherited ones black; the title says it in words too.
		if (!cell.inherited) {
			input.dataset.local = '';
			input.title = `${shown} (${this.#t('local')})`;
		}
		if (cell.error !== undefined) input.dataset.error = '';
		const commit = () => {
			// A field that a redraw removes was not left by its reader.
			if (this.#drawing || input.readOnly || input.value === shown) return;
			this.#commit(cell.reference, input, shown);
		};
		input.addEventListener('change', commit);
		input.addEventListener('keydown', (event) => {
			if (event.key === 'Enter') commit();
			else if (event.key === 'Escape') {
				event.preventDefault();
				if (input.value === shown) this.close();
				else input.value = shown;
			}
		});
		this.#mark(input);
		data.append(input);
		line.append(name, data);
		return line;
	}
	#reason(error: unknown): string {
		return translateRibbonText(this.#locale, editErrorMessage(error));
	}
	#references(): string[] {
		return (this.#sheet?.sections ?? []).flatMap((section) => [
			...section.cells.map((cell) => cell.reference),
			...section.rows.flatMap((row) => row.cells.map((cell) => cell.reference)),
		]);
	}
	/** Add or delete a row of the sheet shown. */
	#editRow(
		row:
			| { type: 'insert-sheet-row'; section: VisioSheetRowSection; name?: string }
			| { type: 'delete-sheet-row'; cell: string },
		success: string,
	): void {
		const target = this.#target;
		if (!target || !this.#editable || !('pageId' in target || 'document' in target)) return;
		if (this.#replaced()) return this.close();
		const where = 'document' in target ? {} : target;
		this.run(async () => {
			try {
				if (row.type === 'insert-sheet-row') this.#before = new Set(this.#references());
				await this.controller.applyEdits([{ ...row, ...where } as VisioEdit]);
				if (row.type === 'delete-sheet-row') this.#tools.select(undefined);
			} catch (error) {
				this.#before = undefined;
				this.#message.textContent = this.#reason(error);
				throw error;
			}
		}, this.#t(success));
	}
	/** Mark the cells one cell reads, and those that read it. */
	async #trace(reference: string): Promise<VisioShapeSheetTrace | undefined> {
		const sheet = this.#sheet;
		if (!sheet) return undefined;
		const trace = await traceVisioShapeSheet(sheet, reference);
		if (sheet !== this.#sheet) return undefined;
		const read = new Set(trace.precedents.map((item) => item.reference));
		const readers = new Set(trace.dependents);
		this.#marks = (cell) =>
			cell === reference ? 'cell' : read.has(cell) ? 'read' : readers.has(cell) ? 'reader' : '';
		for (const input of this.#body.querySelectorAll('input')) this.#mark(input);
		return trace;
	}
	#mark(input: HTMLInputElement): void {
		const mark = this.#marks(input.dataset.cell ?? '');
		if (mark) input.dataset.trace = mark;
		else delete input.dataset.trace;
	}
	/** Open the section of a cell and move the keyboard to it. */
	#go(reference: string): void {
		const { sections } = this.#sheet ?? { sections: [] };
		const index = sections.findIndex((section) =>
			[...section.cells, ...section.rows.flatMap((row) => row.cells)].some(
				(cell) => cell.reference === reference,
			),
		);
		const details = this.#body.children[index];
		if (details instanceof HTMLDetailsElement && !details.open)
			details.querySelector('summary')?.click();
		const input = this.#input(reference);
		input?.focus();
		input?.scrollIntoView?.({ block: 'nearest' });
	}
	#commit(reference: string, input: HTMLInputElement, shown: string): void {
		const target = this.#target;
		if (!target || !('pageId' in target || 'document' in target)) return;
		if (this.#replaced()) return this.close();
		const formula = input.value;
		if (!formula.trim()) {
			input.value = shown;
			this.#message.textContent = this.#t('Type a value or a formula.');
			return;
		}
		// Nothing typed while the edit runs could be kept, so the cell waits for its answer.
		input.readOnly = true;
		input.setAttribute('aria-busy', 'true');
		this.run(
			async () => {
				try {
					await this.controller.applyEdits([
						'document' in target
							? { type: 'set-document-cell', cell: reference, formula }
							: 'shapeId' in target
								? { type: 'set-sheet-cell', ...target, cell: reference, formula }
								: { type: 'set-page-cell', ...target, cell: reference, formula },
					]);
					input.defaultValue = formula;
				} catch (error) {
					input.value = shown;
					this.#message.textContent = `${reference}: ${this.#reason(error)}`;
					throw error;
				} finally {
					input.readOnly = false;
					input.removeAttribute('aria-busy');
				}
			},
			this.#t('Changed {cell}.', { cell: reference }),
		);
	}
}
