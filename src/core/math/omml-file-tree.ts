/** The object trees this package builds, as the tree of an Office Math part in a file. */
import { mathAttribute, type OmmlNode, stripXmlOrderSuffix } from './omml-node';
import { attributeName, schemaOrder } from './omml-to-xml';

/**
 * A copy of `tree` as a reader that keeps the names of a file has it: attributes with their prefix
 * and properties first, which is what `ommlToXml` writes as text. DrawingML stays as it is.
 */
export function ommlToFileTree(tree: OmmlNode, tag = ''): OmmlNode {
	const copy = (value: unknown, name: string): unknown => {
		if (Array.isArray(value)) return value.map((item) => copy(item, name));
		if (name.startsWith('a:')) return value;
		if (name === 'm:t' && typeof value === 'string' && /^\s|\s$/.test(value))
			return { '@_xml:space': 'preserve', '#text': value };
		return value && typeof value === 'object' ? ommlToFileTree(value as OmmlNode, name) : value;
	};
	const out: OmmlNode = {};
	for (const key of schemaOrder(Object.keys(tree))) {
		if (key.startsWith('@_')) {
			const name = tag === 'm:t' && key === '@_space' ? 'xml:space' : attributeName(tag, key);
			out[`@_${name}`] = tree[key];
			continue;
		}
		if (tree[key] === undefined || tree[key] === null) continue;
		const name = stripXmlOrderSuffix(key);
		const value = key === '#text' ? tree[key] : copy(tree[key], name);
		// An empty property list says nothing; it is left out.
		const isEmpty = value && typeof value === 'object' && Object.keys(value).length === 0;
		if (!isEmpty || !name.startsWith('m:') || !name.endsWith('Pr')) out[key] = value;
	}
	return tag === 'm:groupChrPr' ? standingOnBase(out) : out;
}

/**
 * The properties of a brace, for which a converter does not say that it stands above its base
 * (`m:vertJc`): PowerPoint draws such a base small and the brace apart from it.
 */
function standingOnBase({ 'm:ctrlPr': control, ...props }: OmmlNode): OmmlNode {
	const position = props['m:pos'] as OmmlNode | undefined;
	const isAbove = mathAttribute(position, 'val') === 'top' && props['m:vertJc'] === undefined;
	return {
		...props,
		...(isAbove && { 'm:vertJc': { '@_m:val': 'bot' } }),
		...(control !== undefined && { 'm:ctrlPr': control }),
	};
}
