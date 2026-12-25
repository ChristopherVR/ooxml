import { inlineRunPropertiesDomAttrs, pastedEquation, runFormatFromData } from 'ooxml-core/docx/ui';
import type { DOMOutputSpec, Node as ProseMirrorNode, NodeSpec } from 'prosemirror-model';

/**
 * Native MathML display, empty arguments shown as placeholders. The OMML stays in the atom for
 * saving; selecting the equation opens the equation editor (`equation-editing.ts`).
 */
export function equationDom(omml: string, display: boolean): HTMLElement {
	const span = document.createElement('span');
	span.dataset.docxEquation = '1';
	span.className = display ? 'dve-equation dve-equation-display' : 'dve-equation';
	span.contentEditable = 'false';
	span.title = 'Equation (Word layout may differ)';
	const unavailable = () => {
		span.classList.add('dve-equation-unavailable');
		span.setAttribute('role', 'math');
		span.setAttribute('aria-label', 'Equation preview unavailable; source is preserved');
		span.textContent = 'Equation preview unavailable';
	};
	void import('../math/equation-render').then(({ equationPreview, renderEquation }) => {
		const preview = equationPreview(omml, true);
		const math = preview && renderEquation(span.ownerDocument, preview, display, 'Equation');
		if (math) {
			if (math.querySelector('[mathvariant="normal"]')) {
				const inherited = span.isConnected ? getComputedStyle(span).fontFamily : '';
				if (inherited && !/^['"]?cambria math['"]?/iu.test(inherited))
					span.style.setProperty('--dve-equation-text-font', inherited);
			}
			span.append(math);
		} else unavailable();
	}, unavailable);
	return span;
}

export const equationNodeSpec: NodeSpec = {
	group: 'inline',
	inline: true,
	atom: true,
	selectable: true,
	attrs: { omml: { default: '' }, display: { default: false }, format: { default: null } },
	parseDOM: [
		{
			tag: 'span[data-docx-omml]',
			getAttrs: (span) => {
				const equation = pastedEquation(span.dataset.docxOmml ?? '');
				return equation
					? { ...equation, format: runFormatFromData(span.dataset.runProperties) }
					: false;
			},
		},
	],
	toDOM: (node) => equationDom(String(node.attrs.omml), Boolean(node.attrs.display)),
};

/** A copied equation: its source instead of the preview, which is drawn later, and its comments. */
export const equationClipboardSpec = (node: ProseMirrorNode): DOMOutputSpec => [
	'span',
	{ 'data-docx-omml': String(node.attrs.omml), ...inlineRunPropertiesDomAttrs(node) },
];
