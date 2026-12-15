import { html } from 'lit';
import type { PptxElement } from 'ooxml-core/pptx';
import { shapeSelectionDimension } from 'ooxml-core/pptx/editor/render/element-operations';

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
	const { selectedIds, slides, slideIndex, updateSlides } = context.state;
	// Some bindings store only the primary ID for a single selection.
	const ids = selectedIds?.length ? selectedIds : [element.id];
	const multiple = ids.length > 1;
	const slide = slideIndex === undefined ? undefined : slides?.[slideIndex];
	const elements = multiple ? updateSlides && slide?.elements : [element];
	const dimension = (axis: 'height' | 'width', label: string) => {
		const control =
			elements && ids.includes(element.id)
				? shapeSelectionDimension(elements, ids, axis, MAX_ELEMENT_SIZE)
				: undefined;
		return number(
			axis,
			label,
			control ? control.value : element[axis],
			control?.min ?? MIN_ELEMENT_SIZE,
			control?.max ?? MAX_ELEMENT_SIZE,
			'any',
			(value) => {
				if (!control) return;
				const changes = control.patches(value);
				if (!changes.size) return;
				if (!multiple) {
					patch(changes.get(element.id)!);
					return;
				}
				if (!slide || slideIndex === undefined || !updateSlides) return;
				updateSlides((current) => {
					const active = current[slideIndex];
					if (!active || active.id !== slide.id) return current;
					// Recheck membership and locks if another edit arrived before the commit.
					const patches =
						active.elements === slide.elements
							? changes
							: shapeSelectionDimension(active.elements, ids, axis, MAX_ELEMENT_SIZE)?.patches(
									value,
								);
					if (!patches?.size) return current;
					const next = current.slice();
					next[slideIndex] = {
						...active,
						elements: active.elements.map((item) => {
							const size = patches.get(item.id);
							return size ? { ...item, ...size } : item;
						}),
					};
					return next;
				});
			},
			control ? undefined : unavailable,
		);
	};
	return html`${dimension('height', text('pptx.arrange.height', 'Height'))}
	${dimension('width', text('pptx.arrange.width', 'Width'))}`;
}
