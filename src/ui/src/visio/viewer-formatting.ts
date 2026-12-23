import { canEditDiagram } from './controller';
import type {
	VisioEdit,
	VisioShape,
	VisioTextFormatEdit,
	VisioThemeColorRef,
} from 'ooxml-core/visio';
import type { ViewerInlineText } from './viewer-inline-text';
import {
	visioCaretShape,
	visioChangeCaseCommand,
	visioChangeCaseShape,
	visioFormattingShape,
	visioFormatTargetShape,
	visioTextBlockEdit,
	visioTextBlockFrame,
	visioTextBlockShape,
	visioOrderingShape,
	visioFormatRange,
	visioTextFontStep,
	visioTextFontStepCommand,
	visioTextFormattingState,
	visioTextIndentCommand,
	visioTextIndentStep,
	visioTextRangeShape,
	type VisioTextFormattingState,
} from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller';
import type { VisioFormattingAction } from './ribbon-action';
import type { RibbonCommand } from './ribbon-parts';
import { editedTextPart, editedTextSelection } from './edited-text-part';
import { visioFontChoices } from './font-choices';
import { renderPaintMenus } from './viewer-paint-menu';
import { pageAccentColor, renderShapeStyleControls } from './viewer-shape-styles';
import { VISIO_GLOW_TRANSPARENCY } from 'ooxml-core/visio';

type TextPatch = Omit<VisioTextFormatEdit, 'type' | 'pageId' | 'shapeId'>;
type Combo = RibbonCommand & {
	value: string;
	options: { value: string; label: string; disabled?: boolean }[];
};
const sizes = [6, 8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 72];
const toggles = ['bold', 'italic', 'underline', 'strikethrough'] as const;
const horizontal = ['left', 'center', 'right'] as const;
const vertical = ['top', 'middle', 'bottom'] as const;

/** Selection-aware ribbon presentation; all writes go through the controller's edit worker. */
export class ViewerFormatting {
	#outline = '#000000';
	#fontColor = '#000000';
	/** The Theme Colors swatch the split button's colour came from, if any. */
	#fontColorTheme: VisioThemeColorRef | undefined;
	#buttons = new Map<string, RibbonCommand>();
	#menus = new Map<string, RibbonCommand>();
	#combos = new Map<string, Combo>();
	#lastFontDoc: ViewerState['document'] | undefined;
	#lastFamilies: readonly string[] = [];
	#lastFamiliesKey = '';
	#lastFontKey: string | undefined;
	#lastSizeKey: string | undefined;
	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly edit: (run: () => Promise<void>, success: string) => void,
		/** The on-shape text editor: a selection in it takes the text commands. */
		private readonly text: () => ViewerInlineText | undefined = () => undefined,
	) {}
	/** A ribbon tab was built: look the controls up again and give the combos their options. */
	ribbonBuilt(): void {
		this.#buttons.clear();
		this.#menus.clear();
		this.#combos.clear();
		this.#lastFontKey = undefined;
		this.#lastSizeKey = undefined;
	}
	#button(id: string): RibbonCommand | null {
		const cached = this.#buttons.get(id);
		if (cached && cached.isConnected) return cached;
		const found = this.root.querySelector<RibbonCommand>(`[command="${id}"]`);
		if (found) this.#buttons.set(id, found);
		return found;
	}
	#menu(id: string): RibbonCommand | null {
		const cached = this.#menus.get(id);
		if (cached && cached.isConnected) return cached;
		const found = this.root.querySelector<RibbonCommand>(`[data-menu="${id}"]`);
		if (found) this.#menus.set(id, found);
		return found;
	}
	#combo(id: string): Combo | null {
		const cached = this.#combos.get(id);
		if (cached && cached.isConnected) return cached;
		const found = this.root.querySelector<Combo>(`[data-combo="${id}"]`);
		if (found) this.#combos.set(id, found);
		return found;
	}

	run(action: VisioFormattingAction): void {
		const state = this.controller.state;
		if (action.type === 'glow-preset') {
			const page = state.document?.pages[state.pageIndex];
			const color = pageAccentColor(page, action.accent);
			return this.run({
				type: 'shape-format',
				patch: { glow: { size: action.size, color, transparency: VISIO_GLOW_TRANSPARENCY } },
			});
		}
		if (!canEditDiagram(state) || state.loading || state.edit.busy) return;
		const sourceGeneration = this.controller.sourceGeneration;
		const page = state.document?.pages[state.pageIndex];
		const selections = state.selectedShapes;
		if (
			!page ||
			!selections.length ||
			selections.some((selection) => selection.pageId && selection.pageId !== page.id)
		)
			return;
		if (action.type === 'shape-order' && selections.length > 1) return;
		if (action.type === 'change-case') {
			if (selections.some(({ id }) => !visioChangeCaseShape(page, id))) return;
			const edits = selections
				.map(({ id }) => visioChangeCaseCommand(page, id, action.mode))
				.filter((edit) => !!edit);
			// No command means the text already has that case: the edit runner reports no change.
			this.edit(
				async () => (edits.length ? this.controller.applyEdits(edits) : undefined),
				'Changed text case.',
			);
			return;
		}
		if (action.type === 'text-rotate') {
			const blocks = selections.map(({ id }) => visioTextBlockShape(page, id));
			if (blocks.some((shape) => !shape)) return;
			// As Visio: TxtAngle gains 90 degrees and the block keeps its size and pin.
			const edits = blocks.map((shape) => {
				const frame = visioTextBlockFrame(shape!);
				const turns = Math.round(frame.angle / (Math.PI / 2)) + 1;
				return visioTextBlockEdit(page, shape!, {
					...frame,
					angle: (((((turns + 2) % 4) + 4) % 4) - 2) * (Math.PI / 2),
				});
			});
			this.edit(() => this.controller.applyEdits(edits), 'Rotated the text.');
			return;
		}
		if (action.type === 'font-color' && action.value) {
			this.#fontColor = action.value;
			this.#fontColorTheme = action.theme;
		}
		if (this.#formatSelectedText(action)) return;
		const candidates = selections.map(({ id }) =>
			action.type === 'shape-order'
				? visioOrderingShape(page, id)
				: action.type === 'shape-format'
					? visioFormatTargetShape(page, id)
					: visioFormattingShape(page, id),
		);
		if (candidates.some((shape) => !shape)) return;
		const shapes = candidates.filter((shape) => !!shape);
		const aggregate = visioTextFormattingState(shapes);
		if (action.type === 'text-outline' && action.value) this.#outline = action.value;
		const commands: VisioEdit[] = shapes.map((shape) => {
			const target = { pageId: page.id, shapeId: shape.id };
			if (action.type === 'shape-order')
				return { type: 'reorder-shape', ...target, order: action.order };
			if (action.type === 'shape-format')
				return { type: 'format-shape', ...target, ...action.patch };
			if (action.type === 'text-indent')
				return visioTextIndentCommand(page, shape.id, action.direction)!;
			if (action.type === 'font-step')
				return visioTextFontStepCommand(
					page,
					shape.id,
					action.direction === 1 ? 'increase' : 'decrease',
				)!;
			return { type: 'format-text', ...target, ...this.#textPatch(action, aggregate) };
		});
		if (commands.some((command) => !command)) return;
		const current = this.controller.state;
		if (
			current.document !== state.document ||
			current.pageIndex !== state.pageIndex ||
			current.selectedShapes !== selections ||
			this.controller.sourceGeneration !== sourceGeneration
		)
			return;
		this.edit(
			() =>
				action.type === 'shape-format'
					? this.controller.applySelectionEdits(commands)
					: this.controller.applyEdits(commands),
			action.type === 'shape-order' ? 'Updated shape order.' : 'Updated shape formatting.',
		);
	}

	/** The character or paragraph properties a ribbon action sets, given the state it changes. */
	#textPatch(action: VisioFormattingAction, aggregate: VisioTextFormattingState): TextPatch {
		const patch: TextPatch = {};
		switch (action.type) {
			case 'text-outline':
				patch.textOutline = this.#outline;
				break;
			case 'text-effect':
				patch[action.effect] = action.enabled;
				break;
			case 'text-toggle':
				patch[action.property] = !aggregate[action.property];
				break;
			case 'text-bullets':
				patch.bullets = !aggregate.bullets;
				break;
			case 'font-color':
				patch.fontColor = this.#fontColor;
				if (this.#fontColorTheme) patch.fontColorTheme = this.#fontColorTheme;
				break;
			case 'font-family':
				patch.fontFamily = action.value;
				break;
			case 'font-size':
				patch.fontSize = action.value;
				break;
			case 'text-align':
				if (action.axis === 'horizontal') patch.horizontalAlign = action.value;
				else patch.verticalAlign = action.value;
				break;
		}
		return patch;
	}
	/**
	 * The selected text of the shape being edited, as a shape of its own; at an insertion point, the
	 * text typed next.
	 */
	#selectedText(shapes: readonly VisioShape[]): VisioShape | undefined {
		const text = this.text();
		const at = editedTextSelection(text, shapes);
		if (!text || !at) return undefined;
		const shape = text.draftShape(shapes[0]!);
		return at.end > at.start
			? visioTextRangeShape(shape, at.start, at.end)
			: visioCaretShape(shape, at.start, text.caretFormat);
	}
	/** Give the text typed next at the insertion point the format of a character command. */
	#formatTypedText(action: VisioFormattingAction, shapeId: string): void {
		// There is nothing to preview, and choosing a format is not an edit of the drawing.
		if (this.controller.isPreviewing) return;
		const { document, pageIndex } = this.controller.state;
		const page = document?.pages[pageIndex];
		const stored = page && visioFormattingShape(page, shapeId);
		const next = stored && this.#selectedText([stored]);
		if (!next) return;
		if (action.type !== 'font-step')
			return this.text()?.formatCaret(this.#textPatch(action, visioTextFormattingState([next])));
		const fontSize = visioTextFontStep(next, action.direction === 1 ? 'increase' : 'decrease');
		if (fontSize !== undefined) this.text()?.formatCaret({ fontSize });
	}
	/**
	 * While text is edited on the shape, a character command formats the selected characters, or the
	 * ones typed next at an insertion point, and a paragraph command the paragraphs they or the
	 * insertion point are in. What was typed is stored first and the editor stays open. False when
	 * the command is for the shape.
	 */
	#formatSelectedText(action: VisioFormattingAction): boolean {
		const text = this.text();
		const at = text?.selection;
		if (!text || !at) return false;
		const paragraph =
			action.type === 'text-bullets' ||
			action.type === 'text-indent' ||
			(action.type === 'text-align' && action.axis === 'horizontal');
		const character = ['text-toggle', 'font-color', 'font-family', 'font-size', 'font-step'];
		if (!paragraph && !character.includes(action.type)) return false;
		if (!paragraph && at.end === at.start) {
			this.#formatTypedText(action, at.shapeId);
			return true;
		}
		this.edit(async () => {
			// A preview shows the drawing as it is stored, so typing in progress is not in it.
			if (this.controller.isPreviewing && !at.saved) return;
			const { document, pageIndex } = this.controller.state;
			const page = document?.pages[pageIndex];
			const stored = page && visioFormattingShape(page, at.shapeId);
			if (!page || !stored) return;
			// What was typed and its format are one edit, and one undo step.
			const edited = editedTextPart(text, page, stored, at);
			if (!edited) return;
			const { shape, start, end, typed } = edited;
			const part = visioTextRangeShape(shape, start, end);
			let patch: TextPatch;
			if (action.type === 'text-indent') {
				const indentLeft = visioTextIndentStep(part, action.direction);
				if (indentLeft === undefined) return;
				patch = { indentLeft };
			} else if (action.type === 'font-step') {
				const fontSize = visioTextFontStep(part, action.direction === 1 ? 'increase' : 'decrease');
				if (fontSize === undefined) return;
				patch = { fontSize };
			} else patch = this.#textPatch(action, visioTextFormattingState([part]));
			await this.controller.applyEdits([
				...(typed ?? []),
				{
					type: 'format-text',
					pageId: page.id,
					shapeId: shape.id,
					...patch,
					range: visioFormatRange(shape, start, end),
				},
			]);
		}, 'Updated shape formatting.');
		return true;
	}

	render(state: ViewerState): void {
		const page = state.document?.pages[state.pageIndex];
		const selections = state.selectedShapes;
		const selection = state.selectedShape;
		const currentPage = selections.every((item) => !item.pageId || item.pageId === page?.id);
		const candidates =
			page && currentPage ? selections.map((item) => visioFormattingShape(page, item.id)) : [];
		const shapes = candidates.filter((shape) => !!shape);
		const shape = shapes.length === selections.length ? shapes.at(-1) : undefined;
		const styleShapes = shapes;
		const styleShape = shape;
		const selected = this.#selectedText(shapes);
		const aggregate = visioTextFormattingState(selected ? [selected] : shapes);
		const baseReason = state.loading
			? 'Opening diagram.'
			: state.edit.busy
				? 'Updating diagram.'
				: !canEditDiagram(state)
					? 'Open a .vsdx file to edit formatting.'
					: !selection
						? 'Select a shape to edit formatting.'
						: '';
		const reason =
			baseReason ||
			(!shape
				? 'Text formatting needs a shape or a stencil group: not a group drawn on the page, a picture, a stencil connector, a drawn shape on a layer or a shape on a locked layer.'
				: '');
		const styleReason =
			baseReason ||
			(!styleShape
				? 'Formatting needs a shape or a stencil group: not a group drawn on the page, a picture, a stencil connector, a drawn shape on a layer or a shape on a locked layer.'
				: '');
		const set = (element: RibbonCommand | null, disabled: string, pressed?: boolean) => {
			if (!element) return;
			element.disabled = !!disabled;
			const label = element.getAttribute('label') ?? element.getAttribute('aria-label') ?? '';
			element.title = disabled
				? `${label}: ${disabled}`
				: `${label}: source formulas and protection can refuse this edit.`;
			if (pressed !== undefined) element.setAttribute('pressed', String(pressed));
		};
		const button = (id: string) => this.#button(id);
		for (const property of toggles) set(button(property), reason, !!shape && aggregate[property]);
		for (const value of horizontal)
			set(button(`align-${value}`), reason, !!shape && aggregate.horizontalAlign === value);
		set(button('justify'), reason, !!shape && aggregate.horizontalAlign === 'justify');
		set(button('bullets'), reason, !!shape && aggregate.bullets);
		set(
			button('rotate-text'),
			baseReason ||
				(!page || !currentPage || selections.some((item) => !visioTextBlockShape(page, item.id))
					? 'Rotate Text requires top-level two-dimensional shapes.'
					: ''),
		);
		const indentReason =
			reason ||
			(!page ||
			!(selected
				? visioTextIndentStep(selected, 'increase') !== undefined
				: shapes.every((item) => visioTextIndentCommand(page, item.id, 'increase')))
				? 'Indent requires uniform supported paragraph indents.'
				: '');
		set(button('indent-increase'), indentReason);
		set(
			button('indent-decrease'),
			indentReason || (!aggregate.canIndentDecrease ? 'The selected text has no left indent.' : ''),
		);
		set(button('font-color'), reason);
		for (const id of ['text-outline', 'text-effects']) {
			set(this.#menu(id), reason);
		}
		const caseReason =
			baseReason ||
			(!page || !currentPage || selections.some((item) => !visioChangeCaseShape(page, item.id))
				? 'Change Case requires selected shapes with text.'
				: '');
		set(this.#menu('change-case'), caseReason);
		for (const mode of ['sentence', 'lower', 'upper', 'capitalize', 'toggle'])
			set(button(`case-${mode}`), caseReason);
		for (const value of vertical)
			set(button(`align-${value}`), reason, !!shape && aggregate.verticalAlign === value);
		for (const [id, direction] of [
			['grow-font', 'increase'],
			['shrink-font', 'decrease'],
		] as const)
			set(
				button(id),
				reason ||
					(!page ||
					!(selected
						? visioTextFontStep(selected, direction) !== undefined
						: shapes.every((item) => visioTextFontStepCommand(page, item.id, direction)))
						? 'Font-size steps require uniform run sizes within the supported range of 1 to 1000 pt.'
						: ''),
			);
		const font = this.#combo('font');
		const size = this.#combo('font-size');
		if (state.document !== this.#lastFontDoc) {
			this.#lastFontDoc = state.document;
			this.#lastFamilies = visioFontChoices(state.document);
			this.#lastFamiliesKey = this.#lastFamilies.join('\0');
		}
		const families = this.#lastFamilies;
		set(font, reason);
		set(size, reason);
		if (font) {
			const current = aggregate.fontFamily ?? '';
			const hasCurrent = families.includes(current);
			const fontKey = `${this.#lastFamiliesKey}\x01${hasCurrent ? '' : `${current}\x01${selections.length ? 1 : 0}`}`;
			if (fontKey !== this.#lastFontKey) {
				this.#lastFontKey = fontKey;
				const nextOptions: Combo['options'] = families.map((value) => ({ value, label: value }));
				if (!hasCurrent)
					nextOptions.unshift({
						value: current,
						// Office leaves the box blank for a selection with mixed fonts.
						label: current || (selections.length ? '' : 'Font'),
						disabled: true,
					});
				font.options = nextOptions;
			}
			if (font.value !== current) font.value = current;
		}
		if (size) {
			const current =
				shape && aggregate.fontSize !== undefined
					? Number((aggregate.fontSize * 72).toFixed(2))
					: undefined;
			const sizeKey = current === undefined ? `u:${selections.length ? 1 : 0}` : `n:${current}`;
			if (sizeKey !== this.#lastSizeKey) {
				this.#lastSizeKey = sizeKey;
				const nextOptions: Combo['options'] = [
					...new Set([...sizes, ...(current === undefined ? [] : [current])]),
				]
					.sort((a, b) => a - b)
					.map((value) => ({ value: String(value), label: `${value} pt` }));
				if (current === undefined)
					nextOptions.unshift({
						value: '',
						label: selections.length ? '' : 'Size',
						disabled: true,
					});
				size.options = nextOptions;
			}
			const nextSizeValue = current === undefined ? '' : String(current);
			if (size.value !== nextSizeValue) size.value = nextSizeValue;
		}
		renderPaintMenus(this.root, styleShape ? styleShapes : [], styleReason, set);
		renderShapeStyleControls(this.root, styleShape ? styleShapes : [], styleReason, set, page);
		const ordering =
			page && selection && currentPage ? visioOrderingShape(page, selection.id) : undefined;
		const orderReason =
			state.loading || state.edit.busy || !canEditDiagram(state) || !selection
				? baseReason
				: selections.length > 1
					? 'Select one shape to change its drawing order.'
					: !ordering
						? 'Ordering takes a stencil shape off locked layers, or a drawn shape that is not a group, a picture or on a layer.'
						: '';
		const index = ordering && page ? page.shapes.indexOf(ordering) : -1;
		for (const id of ['bring-to-front', 'bring-forward', 'ctx-bring-to-front', 'ctx-bring-forward'])
			set(
				button(id),
				orderReason ||
					(index === (page?.shapes.length ?? 0) - 1 ? 'The shape is already at the front.' : ''),
			);
		for (const id of ['send-to-back', 'send-backward', 'ctx-send-to-back', 'ctx-send-backward'])
			set(button(id), orderReason || (index === 0 ? 'The shape is already at the back.' : ''));
	}
}
