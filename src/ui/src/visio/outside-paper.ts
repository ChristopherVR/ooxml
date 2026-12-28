/**
 * Selectors that only the viewer's own controls can match: the drawn page is SVG whose attributes
 * the renderer writes, never one of these, and it holds no `office-ui-` element.
 */
const CONTROL = /^(office-ui-[^\s>+~]+|.*\[(command|data-(menu|check|action))(="[^"\]]*")?\])$/;
const findsControls = (selector: string): boolean =>
	selector.split(',').every((part) => CONTROL.test(part.trim()));

/**
 * Lets lookups of controls in `root` pass over the page drawn in `viewport`; what they find stays
 * the same. Every state change looks up some 300 ribbon commands, and those of a tab that is not
 * built yet are nowhere: each such lookup would visit every node of the page, 72,000 for a drawing
 * of 6,000 shapes.
 */
export function lookOutsidePaper(root: ShadowRoot, viewport: Element): void {
	/** The first match in document order, in as few lookups as possible. */
	const first = (parent: ParentNode, selector: string): Element | null => {
		for (const node of parent.children) {
			if (parent === viewport && node.classList.contains('paper')) continue;
			if (node.matches(selector)) return node;
			const found = node.contains(viewport) ? first(node, selector) : node.querySelector(selector);
			if (found) return found;
		}
		return null;
	};
	const everywhere = root.querySelector.bind(root);
	root.querySelector = (selector: string) =>
		findsControls(selector) ? first(root, selector) : everywhere(selector);
}
