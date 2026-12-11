// How Print Layout's All Markup marks tracked changes in the DOM: the Draft view classes on text.
import type { InlineRevisionStyle } from 'ooxml-core/docx';
import { addRevisionClasses } from './revision-classes';

/**
 * Marks a text fragment inside a tracked change. Its colour is the author's unless a host sets
 * `--dve-revision-color` (the property Draft view colours changes with) on the page or on these
 * classes, so it can recolour changes without `!important` over an inline colour.
 */
export function markRevisedText(element: HTMLElement, style: InlineRevisionStyle): void {
	addRevisionClasses(element, style.revision);
	element.style.color = `var(--dve-revision-color, ${style.color})`;
}
