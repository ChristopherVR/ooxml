import {
	visioOrgColumns,
	visioOrgPeople,
	type VisioDataTable,
	type VisioOrgColumns,
	type VisioOrgPerson,
} from 'ooxml-core/visio/ui';
import { canEditDiagram, type ViewerController } from './controller';
import { orgColumnsText } from './locales/org-chart-columns';
import { ribbonLocale } from './ribbon-localize';
import { ViewerDialog } from './viewer-dialog';

/** The parts a column can be chosen for, in the order of Visio's wizard. */
const PARTS = [
	['name', 'Name'],
	['reportsTo', 'Reports To'],
	['title', 'Title (optional)'],
	['id', 'Unique ID (optional)'],
	['department', 'Department (optional)'],
	['telephone', 'Telephone (optional)'],
	['email', 'E-Mail (optional)'],
] as const satisfies readonly (readonly [keyof VisioOrgColumns, string])[];
type Part = (typeof PARTS)[number][0];

/**
 * Which columns of an imported sheet hold the people of an org chart and who they report to, for
 * headings the import does not know. Shown as soon as it is made; `people` settles when it closes.
 */
export class OrgColumnsDialog {
	/** The people read with the chosen columns, or `undefined` when the import was given up. */
	readonly people: Promise<VisioOrgPerson[] | undefined>;
	readonly #dialog: ViewerDialog;
	readonly #guess: VisioOrgColumns;
	readonly #selects = new Map<Part, HTMLSelectElement>();
	readonly #source: number;
	readonly #t: (text: string) => string;
	#settle!: (people: VisioOrgPerson[] | undefined) => void;

	constructor(
		root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly table: VisioDataTable,
	) {
		const doc = root.ownerDocument;
		const ribbon = root.querySelector('office-ui-ribbon');
		this.#t = orgColumnsText(ribbon ? ribbonLocale(ribbon) : 'en');
		this.#source = controller.sourceGeneration;
		this.#guess = visioOrgColumns(table);
		this.#dialog = new ViewerDialog(
			root,
			'org-columns-dialog',
			this.#t('Choose the Columns'),
			['OK', 'Cancel'],
			(button) => (button === 'OK' ? this.#accept() : this.close()),
		);
		for (const [name, button] of this.#dialog.buttons) button.setAttribute('label', this.#t(name));
		const intro = doc.createElement('p');
		intro.textContent = this.#t(
			"Choose the column that holds each part of the org chart. Reports To is the manager's name, or their ID when you choose a Unique ID column.",
		);
		this.#dialog.body.append(intro);
		for (const [part, text] of PARTS) this.#dialog.body.append(this.#row(doc, part, text));
		this.people = new Promise((resolve) => {
			this.#settle = resolve;
		});
		const { dialog } = this.#dialog;
		// Escape and the close button give the import up; a settled choice stays as it is.
		dialog.addEventListener('office-dialog-close', () => this.#settle(undefined));
		dialog.addEventListener('office-dialog-closed', () => dialog.remove());
		this.#dialog.show();
		[...this.#selects.values()].find((select) => !select.value)?.focus();
	}
	#row(doc: Document, part: Part, text: string): HTMLLabelElement {
		const row = doc.createElement('label');
		const caption = doc.createElement('span');
		caption.textContent = this.#t(text);
		const select = doc.createElement('select');
		select.name = `org-column-${part}`;
		const option = (value: string, label: string) => {
			const item = doc.createElement('option');
			item.value = value;
			item.textContent = label;
			return item;
		};
		const required = part === 'name' || part === 'reportsTo';
		select.required = required;
		select.append(
			option('', this.#t(required ? '(choose a column)' : '(not used)')),
			...this.table.columns.map((column, index) => option(String(index), column.name.slice(0, 80))),
		);
		const guess = this.#guess[part];
		select.value = guess < 0 ? '' : String(guess);
		this.#selects.set(part, select);
		row.append(caption, select);
		return row;
	}
	#accept(): void {
		const chosen = { ...this.#guess };
		for (const [part, select] of this.#selects)
			chosen[part] = select.value === '' ? -1 : Number(select.value);
		const refuse = (message: string, part: Part) => {
			this.#dialog.error.textContent = this.#t(message);
			this.#selects.get(part)!.focus();
		};
		if (chosen.name < 0) return refuse('Choose the column with the names.', 'name');
		if (chosen.reportsTo < 0)
			return refuse('Choose the column that says who each person reports to.', 'reportsTo');
		if (chosen.name === chosen.reportsTo)
			return refuse('Name and Reports To need different columns.', 'reportsTo');
		const people = visioOrgPeople(this.table, chosen);
		if (typeof people === 'string') return refuse(people, 'name');
		this.#end(people);
	}
	#end(people?: VisioOrgPerson[]): void {
		this.#settle(people);
		this.#dialog.close();
	}
	/** Give the import up. */
	close(): void {
		this.#end();
	}
	/** Another drawing, or one that can no longer be edited, takes no import. */
	render(): void {
		if (!this.#dialog.open) return;
		const { controller } = this;
		if (
			controller.destroyed ||
			controller.sourceGeneration !== this.#source ||
			!canEditDiagram(controller.state)
		)
			this.close();
	}
}
