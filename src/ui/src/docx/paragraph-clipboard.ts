/**
 * The attribute that carries the style and formatting of a paragraph through the clipboard, as
 * `table-clipboard.ts` does for a table: what a pasted one says is checked like a co-author's.
 */
import type { Paragraph } from 'ooxml-core/docx';
import {
	blockControlsOf,
	checkedBlocks,
	controlFromValue,
	paragraphAttrs,
	paragraphFromAttrs,
	parseClipboardData,
} from 'ooxml-core/docx/ui';
import type { DOMOutputSpec, Node } from 'prosemirror-model';

/** What stays with the paragraph that was copied: who changed it, its place and its own source. */
const OWN = [
	'type',
	'id',
	'runs',
	'markRevision',
	'markInsertion',
	'formatRevision',
	'numberingRevision',
	'restoredParagraphPropertiesXml',
	'sourceParagraphPropertiesXml',
	'bookmarks',
	'permissions',
	'contentControl',
	'outerContentControls',
] as const;

const formatOf = (paragraph: Paragraph): Partial<Paragraph> => {
	const format: Partial<Paragraph> = { ...paragraph };
	for (const key of OWN) delete format[key];
	return format;
};

type Specs = Record<string, (node: Node) => DOMOutputSpec>;
type Spec = readonly [string, object, ...unknown[]];
const CONTROLS = 'data-docx-controls';

/** What copied paragraphs and tables carry beside what they show; `whole` has the controls copied. */
export function blockClipboardSpecs(specs: Specs, whole: () => ReadonlySet<string>): Specs {
	const withControls = (spec: DOMOutputSpec, node: Node): DOMOutputSpec => {
		const controls = blockControlsOf(node).filter(({ id }) => whole().has(id));
		if (!controls.length) return spec;
		const [tag, attrs, ...content] = spec as Spec;
		return [tag, { ...attrs, [CONTROLS]: JSON.stringify(controls) }, ...content] as DOMOutputSpec;
	};
	return {
		...specs,
		paragraph: (node) => {
			const [tag, attrs, content] = specs.paragraph!(node) as unknown as Spec;
			const format = JSON.stringify(formatOf(paragraphFromAttrs(node.attrs, '', [])));
			return withControls(
				[tag, { ...attrs, 'data-docx-paragraph': format }, content] as DOMOutputSpec,
				node,
			);
		},
		table: (node) => withControls(specs.table!(node), node),
	};
}

/** The block controls that a pasted paragraph or table is in. */
export function controlsFromDom(element: HTMLElement | string): Record<string, unknown> {
	const data =
		typeof element === 'string'
			? undefined
			: parseClipboardData(element.getAttribute(CONTROLS), 100_000);
	const controls = (Array.isArray(data) ? data : []).flatMap(
		(each) => controlFromValue(each, 'block') ?? [],
	);
	const contentControl = controls.pop();
	return contentControl
		? { contentControl, outerContentControls: controls.length ? controls : null }
		: {};
}

/** The attributes of a pasted `<p>` that says what formatting it has. */
export function paragraphFromDom(element: HTMLElement): Record<string, unknown> | undefined {
	const data = parseClipboardData(element.getAttribute('data-docx-paragraph'));
	if (typeof data !== 'object' || data === null) return undefined;
	const [read] = checkedBlocks([{ ...data, type: 'paragraph', id: '', runs: [] }]);
	const attrs: Record<string, unknown> = paragraphAttrs(formatOf(read as Paragraph) as Paragraph);
	for (const key of OWN) delete attrs[key];
	return attrs;
}
