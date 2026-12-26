import {
	drawingMacro,
	groupDrawingMacros,
	groupKeptMacros,
	keptMacro,
	type KeptMacro,
	type DrawingObject,
	type ShapeNode,
} from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { h } from './dom';
import type { GridView } from './grid-view';

/** What a saved assignment that is no local macro does here, or why it does nothing. */
export function keptMacroReason(ctx: EditorContext, macro: KeptMacro): string {
	return ctx.t(
		ctx.linkedMacro?.(macro)
			? 'The macro {name} is in another workbook. You are asked before that workbook is opened.'
			: macro.kind === 'workbook'
				? 'The macro {name} is in another workbook. It does not run in this editor and is kept when you save.'
				: 'The macro assignment {name} is an expression. It does not run in this editor and is kept when you save.',
		{ name: macro.name },
	);
}

/** A real button gives mouse, touch and keyboard the same activation path.
 * Never dispatch from a pointerdown, a selection change or a synthetic click. */
export function macroButton(
	view: GridView,
	node: HTMLElement,
	drawing: DrawingObject,
	name: string | null,
	label: string,
	member?: ShapeNode,
) {
	const workbook = view.workbook();
	const sheet = view.sheet();
	const keptNow = () =>
		name === null
			? member
				? groupKeptMacros(drawing).get(member)
				: keptMacro(drawing)
			: undefined;
	const button = h(view.doc, 'button', 'xg-macro-button', { type: 'button', 'aria-label': label });
	button.addEventListener('click', (event) => {
		event.stopPropagation();
		if (
			!event.isTrusted ||
			event.ctrlKey ||
			event.shiftKey ||
			event.metaKey ||
			event.altKey ||
			!button.isConnected ||
			node.classList.contains('xg-obj-sel') ||
			!workbook ||
			workbook !== view.workbook() ||
			!sheet ||
			sheet !== view.sheet() ||
			view.ctx.readOnly() ||
			view.ctx.collaborationActive?.() ||
			view.ctx.host.hasAttribute('disable-macros') ||
			sheet.drawings[Number(node.dataset.index)] !== drawing ||
			(name !== null &&
				name !== (member ? groupDrawingMacros(drawing).get(member) : drawingMacro(drawing)))
		)
			return;
		const kept = keptNow();
		const linked = kept && view.ctx.linkedMacro?.(kept);
		if (linked) return linked();
		if (!name || !view.ctx.runAssignedMacro?.(name))
			view.ctx.toast(
				kept
					? keptMacroReason(view.ctx, kept)
					: view.ctx.t(
							drawing.kind === 'formControl'
								? 'The macro assigned to this button is unavailable.'
								: 'The macro assigned to this drawing is unavailable.',
						),
				'warning',
			);
	});
	return button;
}

export function paintDrawingMacro(
	view: GridView,
	node: HTMLElement,
	drawing: DrawingObject,
	macro: string | KeptMacro,
	target?: { member: ShapeNode; slot: SVGForeignObjectElement },
) {
	const name = typeof macro === 'string' ? macro : null;
	const label = view.ctx.t('Run macro {name}', { name: name ?? (macro as KeptMacro).name });
	const button = macroButton(view, node, drawing, name, label, target?.member);
	button.title = typeof macro === 'string' ? label : keptMacroReason(view.ctx, macro);
	button.classList.add('xg-drawing-action');
	button.addEventListener('dblclick', (event) => event.stopPropagation());
	// An image role hides its children from assistive technology.
	node.setAttribute('role', 'group');
	if (target) target.slot.append(button);
	// A PivotChart's field buttons must stay above the chart-wide action.
	else node.insertBefore(button, node.querySelector(':scope > .xg-pivot-chart-buttons'));
	return button;
}
