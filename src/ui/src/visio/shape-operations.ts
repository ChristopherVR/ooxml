import {
	readVisioShapeSheet,
	VISIO_BEHAVIOR_CELLS,
	VISIO_GROUP_BEHAVIORS,
	type VisioBehavior,
	type VisioOperation,
	type VisioShape,
} from 'ooxml-core/visio';
import { editErrorMessage, isEditCancellation, visioNextShapeId } from 'ooxml-core/visio/ui';
import { canEditDiagram, type ViewerController, type ViewerState } from './controller';
import { shapeOperationText } from './locales/shape-operations';
import { ribbonLocale } from './ribbon-localize';
import { choice, fieldset, ViewerDialog } from './viewer-dialog';
import { shapeDesignTargets } from './viewer-shape-design';

/** The check boxes of the Behavior dialog; `not` ones are the opposite of their cell. */
const CHECKS: readonly (readonly [VisioBehavior, label: string, not?: boolean])[] = [
	['noObjHandles', 'Show shape handles', true],
	['noCtlHandles', 'Show control handles', true],
	['noAlignBox', 'Show alignment box', true],
	['nonPrinting', 'Non-printing shape'],
	['isDropSource', 'Add shape to groups on drop'],
	['isTextEditTarget', 'Edit text of group'],
	['isSnapTarget', 'Snap to member shapes'],
	['isDropTarget', 'Accept dropped shapes'],
];
/** The choices, in the order of the numbers their cell can have. */
const CHOICES: readonly (readonly [VisioBehavior, label: string, choices: readonly string[]])[] = [
	['resizeMode', 'Resize behavior', ["Use group's setting", 'Reposition only', 'Scale with group']],
	['selectMode', 'Group selection', ['Group only', 'Group first', 'Members first']],
	['displayMode', 'Group data', ['Hide', 'Behind member shapes', 'In front of member shapes']],
];
/** The rest is saved for Visio, which this viewer does not do itself. */
const NOTE =
	'This viewer follows Non-printing shape, Resize behavior and Group data. The other settings are saved for Visio.';
type Behavior = Partial<Record<VisioBehavior, number>>;

/**
 * Developer > Operations, which make new outlines of the selected shapes and select the result, and
 * Developer > Behavior. Loaded, with its wording, when one of them is first used.
 */
export class ShapeOperations {
	readonly offset: ViewerDialog;
	readonly behavior: ViewerDialog;
	readonly #distance: HTMLInputElement;
	readonly #boxes = new Map<VisioBehavior, HTMLInputElement>();
	readonly #lists = new Map<VisioBehavior, HTMLSelectElement>();
	/** What only a group has. */
	readonly #group: HTMLFieldSetElement;
	/** The captions with their English text. */
	readonly #captions: { element: HTMLElement; text: string }[] = [];
	#target: { generation: number; pageId: string; shapes: readonly VisioShape[] } | undefined;
	/** What the Behavior dialog was opened with. */
	#current: Behavior = {};
	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly announce: (message: string) => void,
	) {
		const doc = root.ownerDocument;
		const dialog = (className: string, heading: string, apply: () => Promise<void>) =>
			new ViewerDialog(root, className, heading, ['OK', 'Cancel'], (button) =>
				button === 'OK' ? void apply() : this.close(),
			);
		const caption = (element: HTMLElement, text: string): HTMLElement => {
			this.#captions.push({ element, text });
			return element;
		};
		const labelled = (text: string, field: HTMLElement): HTMLElement => {
			const row = doc.createElement('label');
			row.append(caption(doc.createElement('span'), text), field);
			return row;
		};
		this.offset = dialog('shape-offset-dialog', 'Offset', () => this.#applyOffset());
		this.#distance = doc.createElement('input');
		this.#distance.type = 'number';
		this.#distance.name = 'distance';
		this.#distance.step = 'any';
		this.#distance.value = '0.25';
		this.#distance.addEventListener('keydown', (event) => {
			if (event.key !== 'Enter') return;
			event.preventDefault();
			void this.#applyOffset();
		});
		this.offset.body.append(labelled('Distance (in)', this.#distance));

		this.behavior = dialog('shape-behavior-dialog', 'Behavior', () => this.#applyBehavior());
		const rows = CHECKS.map(([name, text]) => {
			const { row, input } = choice(doc, 'checkbox', name, name, '');
			row.append(caption(doc.createElement('span'), text));
			this.#boxes.set(name, input);
			return row;
		});
		const lists = CHOICES.map(([name, text, choices]) => {
			const list = doc.createElement('select');
			list.name = name;
			for (const [value, label] of choices.entries()) {
				const option = doc.createElement('option');
				option.value = String(value);
				list.append(caption(option, label));
			}
			this.#lists.set(name, list);
			return labelled(text, list);
		});
		const ofGroup = (name: VisioBehavior) => VISIO_GROUP_BEHAVIORS.includes(name);
		const own = doc.createElement('div');
		own.className = 'shape-protection-locks';
		own.append(...rows.filter((_, i) => !ofGroup(CHECKS[i]![0])));
		this.#group = fieldset(
			doc,
			'',
			...lists.filter((_, i) => ofGroup(CHOICES[i]![0])),
			...rows.filter((_, i) => ofGroup(CHECKS[i]![0])),
		);
		caption(this.#group.querySelector('legend')!, 'Group behavior');
		this.behavior.body.append(
			own,
			...lists.filter((_, i) => !ofGroup(CHOICES[i]![0])),
			this.#group,
			caption(doc.createElement('p'), NOTE),
		);
	}
	/** Words both dialogs in the language of the ribbon and lets their fields be used. */
	#label(text: (english: string) => string): void {
		for (const { element, text: english } of this.#captions) element.textContent = text(english);
		this.offset.dialog.setAttribute('heading', text('Offset'));
		this.behavior.dialog.setAttribute('heading', text('Behavior'));
		for (const { buttons } of [this.offset, this.behavior])
			for (const [name, button] of buttons) button.setAttribute('label', text(name));
		// An edit closes the dialog while its fields wait for it.
		this.offset.busy(false);
		this.behavior.busy(false);
	}
	get #text(): (english: string) => string {
		const ribbon = this.root.querySelector('office-ui-ribbon');
		return shapeOperationText(ribbon ? ribbonLocale(ribbon) : 'en');
	}
	async start(command: VisioOperation | 'behavior'): Promise<void> {
		const { state } = this.controller;
		const page = state.document?.pages[state.pageIndex];
		const shapes = shapeDesignTargets(state);
		if (!page || !shapes.length) return;
		this.close();
		this.#target = { generation: this.controller.documentGeneration, pageId: page.id, shapes };
		if (command === 'behavior') return this.#openBehavior(shapes[0]!);
		if (command !== 'offset') {
			const refused = await this.#operate(command);
			if (refused) this.announce(refused);
			return;
		}
		this.#label(this.#text);
		this.offset.show();
		this.#distance.focus();
		this.#distance.select();
	}
	/** Runs an operation and selects what it made. Returns why it was refused, in words. */
	async #operate(operation: VisioOperation, distance?: number): Promise<string | undefined> {
		const target = this.#target;
		const page = this.controller.state.document?.pages.find((item) => item.id === target?.pageId);
		if (!target || !page || target.generation !== this.controller.documentGeneration)
			return undefined;
		const text = this.#text;
		try {
			const newShapeId = visioNextShapeId(page);
			await this.controller.applyEdits([
				{
					type: 'shape-operation',
					operation,
					pageId: page.id,
					shapeIds: target.shapes.map((shape) => shape.id),
					newShapeId,
					...(distance === undefined ? {} : { distance }),
				},
			]);
			const { state } = this.controller;
			const now = state.document?.pages[state.pageIndex];
			const made =
				now?.id === page.id
					? now.shapes.filter((shape) => Number(shape.id) >= Number(newShapeId))
					: [];
			this.controller.selectShapes(
				made.map((shape) => ({ id: shape.id, name: shape.name, pageId: page.id })),
			);
			await this.#finish();
			this.announce(
				made.length === 1
					? text('Made 1 shape.')
					: text('Made {count} shapes.').replace('{count}', String(made.length)),
			);
			return undefined;
		} catch (error) {
			return isEditCancellation(error) ? undefined : text(editErrorMessage(error));
		}
	}
	async #applyOffset(): Promise<void> {
		if (!this.offset.open || this.controller.state.edit.busy) return;
		const distance = Number(this.#distance.value);
		if (!(distance > 0) || distance > 1000) {
			this.offset.error.textContent = this.#text('Type a distance above 0 and up to 1000 inches.');
			return;
		}
		this.offset.error.textContent = '';
		const refused = await this.#operate('offset', distance);
		if (refused) this.offset.error.textContent = refused;
	}
	async #openBehavior(shape: VisioShape): Promise<void> {
		const target = this.#target!;
		const current: Behavior = {};
		try {
			const sheet = await readVisioShapeSheet(this.controller.exportVsdx().bytes, {
				pageId: target.pageId,
				shapeId: shape.id,
			});
			const values = new Map(
				sheet.sections.flatMap(({ cells }) => cells.map((cell) => [cell.name, cell.value])),
			);
			for (const [name, [cell, unset]] of Object.entries(VISIO_BEHAVIOR_CELLS)) {
				const value = values.get(cell)?.trim();
				current[name as VisioBehavior] = !value
					? unset
					: /^(true|false)$/i.test(value)
						? Number(/^t/i.test(value))
						: Number(value);
			}
		} catch (error) {
			this.announce(editErrorMessage(error));
			return;
		}
		// Another command, drawing or selection can have come in between.
		if (this.#target !== target || target.generation !== this.controller.documentGeneration) return;
		if (shapeDesignTargets(this.controller.state)[0]?.id !== shape.id) return;
		this.#current = current;
		this.#label(this.#text);
		for (const [name, , not] of CHECKS) this.#boxes.get(name)!.checked = !!current[name] !== !!not;
		for (const [name, , choices] of CHOICES) {
			const list = this.#lists.get(name)!;
			// A number that is none of the choices is shown as it is, and kept.
			list.querySelector('[data-other]')?.remove();
			const value = String(current[name]);
			if (!choices[Number(value)]) {
				const option = list.ownerDocument.createElement('option');
				option.dataset.other = '';
				option.value = option.textContent = value;
				list.append(option);
			}
			list.value = value;
		}
		this.#group.hidden = shape.kind !== 'group';
		this.behavior.show();
		this.#boxes.get(CHECKS[0]![0])!.focus();
	}
	async #applyBehavior(): Promise<void> {
		const target = this.#target;
		if (!target || !this.behavior.open || this.controller.state.edit.busy) return;
		const shape = target.shapes[0]!;
		const wanted: Behavior = {};
		for (const [name, , not] of CHECKS) {
			const { checked } = this.#boxes.get(name)!;
			// A cell with another number than 1 that also means yes stays as it is.
			if (checked !== (!!this.#current[name] !== !!not)) wanted[name] = Number(checked !== !!not);
		}
		for (const [name] of CHOICES) {
			const value = Number(this.#lists.get(name)!.value);
			if (value !== this.#current[name]) wanted[name] = value;
		}
		if (shape.kind !== 'group') for (const name of VISIO_GROUP_BEHAVIORS) delete wanted[name];
		if (!Object.keys(wanted).length) return this.close();
		const text = this.#text;
		this.behavior.error.textContent = '';
		try {
			await this.controller.applyEdits([
				{
					type: 'set-shape-behavior',
					pageId: target.pageId,
					shapeId: shape.id,
					behavior: wanted,
				},
			]);
			await this.#finish();
			this.announce(text('Changed the behavior.'));
		} catch (error) {
			if (!isEditCancellation(error))
				this.behavior.error.textContent = text(editErrorMessage(error));
		}
	}
	/**
	 * Closes the dialog and puts the keyboard back on the drawing: the command that had it is
	 * disabled while an edit runs, which drops the focus.
	 */
	async #finish(): Promise<void> {
		this.close();
		for (const { dialog } of [this.offset, this.behavior])
			await (dialog as HTMLElement & { updateComplete?: Promise<unknown> }).updateComplete;
		this.root.querySelector<HTMLElement>('.viewport')?.focus({ preventScroll: true });
	}
	close(): void {
		this.#target = undefined;
		this.offset.close();
		this.behavior.close();
	}
	/** Another drawing closes a dialog that no longer shows its shapes. */
	render(state: ViewerState): void {
		for (const form of [this.offset, this.behavior]) {
			if (!form.open) continue;
			if (
				!canEditDiagram(state) ||
				state.loading ||
				this.#target?.generation !== this.controller.documentGeneration
			)
				this.close();
			else form.busy(state.edit.busy);
		}
	}
	dispose(): void {
		this.close();
		this.offset.dialog.remove();
		this.behavior.dialog.remove();
	}
}
