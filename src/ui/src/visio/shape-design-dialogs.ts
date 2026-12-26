import {
	VISIO_METADATA_TEXT_LIMIT,
	VISIO_PROTECTION_PARTS,
	VISIO_SHAPE_NAME_LIMIT,
	type VisioDocumentProtection,
	type VisioEdit,
	type VisioShape,
	type VisioShapeLock,
	type VisioShapeSpecial,
} from 'ooxml-core/visio';
import { editErrorMessage, isEditCancellation, VISIO_TEXT_LANGUAGES } from 'ooxml-core/visio/ui';
import { canEditDiagram, type ViewerController, type ViewerState } from './controller';
import {
	shapeDesignText,
	VISIO_LOCK_LABELS,
	VISIO_PROTECTION_LABELS,
	type ShapeDesignTranslate,
} from './locales/shape-design';
import type { VisioShapeDesignKind } from './ribbon-action';
import { translateRibbonText, type VisioLocale } from './ribbon-locale';
import { ribbonLocale } from './ribbon-localize';
import { choice, ViewerDialog } from './viewer-dialog';
import { shapeDesignTargets } from './viewer-shape-design';

/** The texts under the name, in the dialog's order. */
const SPECIAL = [
	['help', 'Help'],
	['copyright', 'Copyright'],
	['data1', 'Data 1'],
	['data2', 'Data 2'],
	['data3', 'Data 3'],
] as const satisfies readonly (readonly [keyof VisioShapeSpecial, string])[];
type SpecialField = (typeof SPECIAL)[number][0];
type Part = keyof VisioDocumentProtection;
const LOCKS = Object.keys(VISIO_LOCK_LABELS) as VisioShapeLock[];
interface Target {
	generation: number;
	pageId: string;
	/** Empty for Protect Document. */
	shapes: readonly VisioShape[];
}

/**
 * Visio's Shape Name, Protection and Protect Document dialogs. Shape Name saves the name, the texts
 * and the language kept with the shape in one undo step. Protection covers every selected shape in
 * one step too: a box the shapes do not agree on is shown undecided and is left alone until it is
 * clicked.
 */
export class ShapeDesignDialogs {
	readonly name: ViewerDialog;
	readonly protection: ViewerDialog;
	readonly document: ViewerDialog;
	readonly #parts = new Map<Part, { caption: HTMLElement; input: HTMLInputElement }>();
	readonly #documentNote: HTMLElement;
	readonly #facts: HTMLElement;
	readonly #nameLabel: HTMLSpanElement;
	readonly #nameInput: HTMLInputElement;
	readonly #special = new Map<
		SpecialField,
		{ caption: HTMLElement; input: HTMLInputElement | HTMLTextAreaElement }
	>();
	readonly #languageLabel: HTMLSpanElement;
	readonly #languageSelect: HTMLSelectElement;
	readonly #boxes = new Map<VisioShapeLock, { caption: HTMLElement; input: HTMLInputElement }>();
	readonly #sets: HTMLButtonElement[];
	readonly #note: HTMLElement;
	#target: Target | undefined;
	#locale: VisioLocale = 'en';

	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly announce: (message: string) => void,
	) {
		const doc = root.ownerDocument;
		const dialog = (className: string, heading: string) =>
			new ViewerDialog(root, className, heading, ['OK', 'Cancel'], (button) => {
				if (button === 'OK') void this.#apply();
				else this.close();
			});
		this.name = dialog('shape-name-dialog', 'Shape Name');
		this.#facts = doc.createElement('p');
		const label = doc.createElement('label');
		this.#nameLabel = doc.createElement('span');
		this.#nameInput = doc.createElement('input');
		this.#nameInput.type = 'text';
		this.#nameInput.name = 'shape-name';
		this.#nameInput.maxLength = VISIO_SHAPE_NAME_LIMIT;
		this.#nameInput.autocomplete = 'off';
		this.#nameInput.addEventListener('keydown', (event) => {
			if (event.key !== 'Enter') return;
			event.preventDefault();
			void this.#apply();
		});
		label.append(this.#nameLabel, this.#nameInput);
		this.name.body.append(this.#facts, label);
		for (const [field] of SPECIAL) {
			const row = doc.createElement('label');
			const caption = doc.createElement('span');
			// A Data text can have several lines.
			const input = doc.createElement(field.startsWith('data') ? 'textarea' : 'input');
			if (input instanceof HTMLTextAreaElement) input.rows = 2;
			else input.type = 'text';
			input.name = `shape-${field}`;
			input.maxLength = VISIO_METADATA_TEXT_LIMIT;
			row.append(caption, input);
			this.#special.set(field, { caption, input });
			this.name.body.append(row);
		}
		const languageRow = doc.createElement('label');
		this.#languageLabel = doc.createElement('span');
		this.#languageSelect = doc.createElement('select');
		this.#languageSelect.name = 'shape-language';
		languageRow.append(this.#languageLabel, this.#languageSelect);
		this.name.body.append(languageRow);

		this.protection = dialog('shape-protection-dialog', 'Protection');
		const boxes = <Key extends string>(
			prefix: string,
			keys: readonly Key[],
			rows: Map<Key, { caption: HTMLElement; input: HTMLInputElement }>,
		) => {
			const list = doc.createElement('div');
			list.className = 'shape-protection-locks';
			list.setAttribute('role', 'group');
			for (const key of keys) {
				const { row, input } = choice(doc, 'checkbox', `${prefix}-${key}`, key, '');
				const caption = doc.createElement('span');
				row.append(caption);
				rows.set(key, { caption, input });
				list.append(row);
			}
			return list;
		};
		const list = boxes('lock', LOCKS, this.#boxes);
		this.#sets = [true, false].map((checked) => {
			const button = doc.createElement('button');
			button.type = 'button';
			button.addEventListener('click', () => {
				for (const { input } of this.#boxes.values()) {
					input.indeterminate = false;
					input.checked = checked;
				}
			});
			return button;
		});
		const sets = doc.createElement('div');
		sets.className = 'shape-protection-sets';
		sets.append(...this.#sets);
		this.#note = doc.createElement('p');
		this.protection.body.append(list, sets, this.#note);

		this.document = dialog('document-protection-dialog', 'Protect Document');
		this.#documentNote = doc.createElement('p');
		this.document.body.append(
			boxes('protect', VISIO_PROTECTION_PARTS, this.#parts),
			this.#documentNote,
		);
	}
	get #t(): ShapeDesignTranslate {
		return shapeDesignText(this.#locale);
	}
	open(kind: VisioShapeDesignKind): void {
		const { state } = this.controller;
		const shapes = shapeDesignTargets(state);
		const page = state.document?.pages[state.pageIndex];
		if (!page || (kind !== 'document' && !shapes.length)) return;
		this.#target = { generation: this.controller.documentGeneration, pageId: page.id, shapes };
		const ribbon = this.root.querySelector('office-ui-ribbon');
		this.#locale = ribbon ? ribbonLocale(ribbon) : 'en';
		if (kind === 'name') this.#openName(shapes[0]!, state);
		else if (kind === 'protection') this.#openProtection(shapes);
		else this.#openDocument(state);
	}
	#label(dialog: ViewerDialog, heading: string): void {
		dialog.dialog.setAttribute('heading', heading);
		for (const [name, button] of dialog.buttons) button.setAttribute('label', this.#t(name));
		dialog.busy(false);
	}
	#openName(shape: VisioShape, state: ViewerState): void {
		const t = this.#t;
		const master = state.document?.masters?.find((item) => item.id === shape.masterId);
		this.#label(this.name, t('Shape Name'));
		this.#facts.textContent = [
			`${t('ID')}: ${shape.id}`,
			...(master ? [`${t('Master')}: ${master.name.slice(0, 120)}`] : []),
			`${t('Type')}: ${t(shape.kind)}`,
		].join(' · ');
		this.#nameLabel.textContent = t('Name');
		this.#nameInput.value = currentName(shape);
		for (const [field, caption] of SPECIAL) {
			const row = this.#special.get(field)!;
			row.caption.textContent = t(caption);
			row.input.value = shape.special?.[field] ?? '';
		}
		// As in Visio, a copyright is written once.
		const copyright = this.#special.get('copyright')!.input;
		copyright.readOnly = !!shape.special?.copyright;
		copyright.title = copyright.readOnly
			? t('The copyright of a shape cannot be changed once it is set.')
			: '';
		this.#languageLabel.textContent = t('Language');
		const language = currentLanguage(shape);
		const known = VISIO_TEXT_LANGUAGES.some((item) => item.id === language);
		const doc = this.root.ownerDocument;
		this.#languageSelect.replaceChildren(
			...[
				{ id: 0, label: t('(not set)') },
				...(known || !language
					? []
					: [{ id: language, label: t('Language {id}', { id: String(language) }) }]),
				...VISIO_TEXT_LANGUAGES,
			].map(({ id, label }) => {
				const option = doc.createElement('option');
				option.value = String(id);
				option.textContent = label;
				return option;
			}),
		);
		this.#languageSelect.value = String(language);
		this.name.show();
		this.#nameInput.focus();
		this.#nameInput.select();
	}
	#openProtection(shapes: readonly VisioShape[]): void {
		const t = this.#t;
		this.#label(this.protection, t('Protection'));
		this.#boxes
			.get('width')!
			.input.closest('[role="group"]')!
			.setAttribute('aria-label', t('Protect'));
		for (const [lock, { caption, input }] of this.#boxes) {
			caption.textContent = t(VISIO_LOCK_LABELS[lock]);
			const set = shapes.filter((shape) => shape.locks?.[lock]).length;
			input.checked = set === shapes.length;
			input.indeterminate = set > 0 && set < shapes.length;
		}
		this.#sets[0]!.textContent = t('All');
		this.#sets[1]!.textContent = t('None');
		this.#note.textContent = t(
			'From selection takes effect once Protect Document also covers shapes.',
		);
		this.protection.show();
		this.#boxes.get('width')!.input.focus();
	}
	#openDocument(state: ViewerState): void {
		const t = this.#t;
		this.#label(this.document, t('Protect Document'));
		this.#parts
			.get('styles')!
			.input.closest('[role="group"]')!
			.setAttribute('aria-label', t('Protect'));
		for (const [part, { caption, input }] of this.#parts) {
			caption.textContent = t(VISIO_PROTECTION_LABELS[part]);
			input.checked = !!state.document?.protection?.[part];
		}
		this.#documentNote.textContent = t(
			'Shapes keeps shapes that are protected from selection from being selected. Protection has no password and does not encrypt the file.',
		);
		this.document.show();
		this.#parts.get('styles')!.input.focus();
	}
	#edits({ pageId, shapes }: Target): VisioEdit[] {
		if (this.document.open) {
			const current = this.controller.state.document?.protection;
			const changed = VISIO_PROTECTION_PARTS.filter(
				(part) => this.#parts.get(part)!.input.checked !== !!current?.[part],
			).map((part) => [part, this.#parts.get(part)!.input.checked] as const);
			return changed.length
				? [{ type: 'set-document-protection', ...Object.fromEntries(changed) }]
				: [];
		}
		if (this.name.open) {
			const shape = shapes[0]!;
			const name = this.#nameInput.value.trim();
			const texts = SPECIAL.map(
				([field]) => [field, this.#special.get(field)!.input.value] as const,
			);
			const changed = texts.filter(([field, value]) => value !== (shape.special?.[field] ?? ''));
			const language = Number(this.#languageSelect.value);
			const target = { pageId, shapeId: shape.id };
			return [
				...(name === currentName(shape)
					? []
					: [{ type: 'set-shape-name' as const, ...target, name }]),
				...(changed.length
					? [{ type: 'set-shape-special' as const, ...target, ...Object.fromEntries(changed) }]
					: []),
				...(Number.isInteger(language) && language !== currentLanguage(shape)
					? [{ type: 'format-text' as const, ...target, language }]
					: []),
			];
		}
		return shapes.flatMap((shape) => {
			const changed = LOCKS.filter((lock) => {
				const { input } = this.#boxes.get(lock)!;
				return !input.indeterminate && input.checked !== !!shape.locks?.[lock];
			}).map((lock) => [lock, this.#boxes.get(lock)!.input.checked] as const);
			return changed.length
				? [
						{
							type: 'set-shape-protection' as const,
							pageId,
							shapeId: shape.id,
							locks: Object.fromEntries(changed),
						},
					]
				: [];
		});
	}
	async #apply(): Promise<void> {
		const target = this.#target;
		const dialog = [this.name, this.protection, this.document].find((item) => item.open);
		if (!target || !dialog || target.generation !== this.controller.documentGeneration) return;
		if (this.controller.state.edit.busy) return;
		const edits = this.#edits(target);
		if (!edits.length) return this.close();
		dialog.error.textContent = '';
		try {
			await this.controller.applyEdits(edits);
			if (this.#target === target) this.close();
			this.announce(
				this.#t(
					{
						'set-shape-name': 'Renamed the shape.',
						'set-shape-special': 'Updated the shape information.',
						'format-text': 'Updated the shape information.',
					}[edits[0]!.type as string] ?? 'Protection changed.',
				),
			);
		} catch (error) {
			if (dialog.open && this.#target === target && !isEditCancellation(error))
				dialog.error.textContent = this.#reason(editErrorMessage(error));
		}
	}
	/** The writer's refusal, which names the ShapeSheet cell it is about. */
	#reason(message: string): string {
		const cell = /^Lock\w+(?= is )/.exec(message)?.[0];
		return cell
			? this.#t(`{cell}${message.slice(cell.length)}`, { cell })
			: this.#t(translateRibbonText(this.#locale, message));
	}
	close(): void {
		this.#target = undefined;
		this.name.close();
		this.protection.close();
		this.document.close();
	}
	/** Another drawing, or an edit made elsewhere, closes a dialog that no longer shows the shapes. */
	render(state: ViewerState): void {
		const dialog = [this.name, this.protection, this.document].find((item) => item.open);
		if (!dialog) return;
		if (
			!canEditDiagram(state) ||
			state.loading ||
			this.#target?.generation !== this.controller.documentGeneration
		)
			this.close();
		else dialog.busy(state.edit.busy);
	}
	dispose(): void {
		this.close();
		this.name.dialog.remove();
		this.protection.dialog.remove();
		this.document.dialog.remove();
	}
}

/** What Visio calls a shape nobody named. */
const currentName = (shape: VisioShape): string =>
	shape.name === `Shape ${shape.id}` ? `Sheet.${shape.id}` : shape.name;

/** The shape's current text language (Char.LangID), or 0 when unset. */
const currentLanguage = (shape: VisioShape): number =>
	(shape.text.runs[0] ?? shape.text).language ?? 0;
