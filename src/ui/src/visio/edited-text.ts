/**
 * Mark the drawn shape whose text is being edited, and what shows that text a second time: the
 * reflection of a group it is in, and the letters in the glow of such a group. They are marked here
 * because a `:has()` rule for them makes WebKit look through the page for every node it adds or
 * removes: seconds for each drawing of a page with thousands of shapes.
 */
export function markEditedText(shape: Element | null | undefined, editing: boolean): void {
	if (!shape) return;
	shape.toggleAttribute('data-editing-text', editing);
	for (
		let node: Element | null = shape;
		node && !node.matches('svg.paper');
		node = node.parentElement
	)
		for (let copy = node.previousElementSibling; copy; copy = copy.previousElementSibling)
			// The shape's own reflection is inside it; one beside it belongs to something else.
			if (copy.matches(node === shape ? '[data-glow]' : '[data-glow],[data-reflection]'))
				copy.toggleAttribute('data-edited-copy', editing);
}
