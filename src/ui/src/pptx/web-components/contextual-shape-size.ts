import { html } from 'lit';
import type { PptxElement } from 'ooxml-core/pptx';

import { canInteractWithElement } from '../render/element-locks';
import { MIN_ELEMENT_SIZE } from '../render/inspector/element-geometry-fields';
import type { ContextualControls, ContextualFields } from './contextual-ribbon-fields';

// Match the existing audio and video Format Size fields, in slide pixels.
const MAX_ELEMENT_SIZE = 9600;

export function renderShapeSizeControls(
	context: ContextualControls,
	fields: ContextualFields,
	element: PptxElement,
) {
	const { text, number, patch, unavailable } = fields;
	// A binding can represent its single primary selection separately from the ID list.
	const ids = context.state.selectedIds;
	const singleShape =
		(element.type === 'shape' || element.type === 'text') &&
		(!ids?.length || (ids.length === 1 && ids[0] === element.id));
	const preserveAspect = !canInteractWithElement(element, 'changeAspect');
	const aspect = element.width / element.height;
	const reason =
		!singleShape ||
		!canInteractWithElement(element, 'resize') ||
		(preserveAspect && (!(aspect > 0) || !Number.isFinite(aspect)))
			? unavailable
			: undefined;
	const dimension = (axis: 'height' | 'width', label: string) => {
		const other = axis === 'height' ? 'width' : 'height';
		const otherScale = !reason && preserveAspect ? (axis === 'height' ? aspect : 1 / aspect) : 1;
		// Both sides stay in the supported range when one field drives a locked ratio.
		const min = Math.max(MIN_ELEMENT_SIZE, MIN_ELEMENT_SIZE / otherScale);
		const max = Math.min(MAX_ELEMENT_SIZE, MAX_ELEMENT_SIZE / otherScale);
		return number(
			axis,
			label,
			element[axis],
			min,
			max,
			'any',
			(value) =>
				patch(preserveAspect ? { [axis]: value, [other]: value * otherScale } : { [axis]: value }),
			reason ?? (min > max ? unavailable : undefined),
		);
	};
	return html`${dimension('height', text('pptx.arrange.height', 'Height'))}
	${dimension('width', text('pptx.arrange.width', 'Width'))}`;
}
