/**
 * The character format of equations in DrawingML text. Every run has it in its `a:rPr`, and every
 * bar, sign and bracket in the `m:ctrlPr` of its structure. A converter knows nothing of it.
 */
import { mathAttribute, type OmmlNode, stripXmlOrderSuffix, STRUCTURES } from './omml-node';
import { readRunText } from './omml-to-latex-helpers';

const isNode = (value: unknown): value is OmmlNode =>
	Boolean(value) && typeof value === 'object' && !Array.isArray(value);

/** The format that most characters of `math` have; `undefined` when its runs have none. */
export function drawingFormatOf(math: OmmlNode): OmmlNode | undefined {
	const formats = new Map<string, { format: OmmlNode; characters: number }>();
	const visit = (node: OmmlNode): void => {
		for (const [key, value] of Object.entries(node)) {
			const isRun = stripXmlOrderSuffix(key) === 'm:r';
			for (const item of Array.isArray(value) ? value : [value]) {
				if (!isNode(item)) continue;
				if (!isRun) {
					visit(item);
					continue;
				}
				const format = item['a:rPr'];
				if (!isNode(format)) continue;
				const name = JSON.stringify(format);
				const known = formats.get(name) ?? { format, characters: 0 };
				known.characters += Math.max(1, readRunText(item).length);
				formats.set(name, known);
			}
		}
	};
	visit(math);
	let most: { format: OmmlNode; characters: number } | undefined;
	for (const each of formats.values()) if (!most || each.characters > most.characters) most = each;
	return most?.format;
}

/** The weight and slant of a run as its math style has them, so that the two agree. */
function slant(run: OmmlNode): OmmlNode {
	const props = isNode(run['m:rPr']) ? run['m:rPr'] : {};
	const style = isNode(props['m:sty']) ? mathAttribute(props['m:sty'], 'val') : undefined;
	const isText = props['m:nor'] !== undefined;
	return {
		'@_b': style === 'b' || style === 'bi' ? '1' : '0',
		'@_i': isText || style === 'p' || style === 'b' ? '0' : '1',
	};
}

/** A copy of `math` in which everything that has no format of its own has `format`. */
export function withDrawingFormat(math: OmmlNode, format: OmmlNode): OmmlNode {
	const { '@_b': _bold, '@_i': _italic, ...look } = format;
	const visit = (value: unknown, tag: string): unknown => {
		if (Array.isArray(value)) return value.map((item) => visit(item, tag));
		if (tag === 'm:r') {
			if (!isNode(value) || value['a:rPr'] !== undefined) return value;
			const { 'm:rPr': props, ...rest } = value;
			const own = { ...slant(value), ...look };
			return { ...(props !== undefined && { 'm:rPr': props }), 'a:rPr': own, ...rest };
		}
		const isStructure = STRUCTURES.has(tag);
		if (tag.endsWith('Pr') || (!isNode(value) && !isStructure)) return value;
		const copy: OmmlNode = {};
		for (const [key, item] of Object.entries(isNode(value) ? value : {}))
			copy[key] = visit(item, stripXmlOrderSuffix(key));
		if (!isStructure) return copy;
		const { [`${tag}Pr`]: props, ...rest } = copy;
		const own = isNode(props) ? props : {};
		if (own['m:ctrlPr'] !== undefined) return copy;
		return {
			[`${tag}Pr`]: { ...own, 'm:ctrlPr': { 'a:rPr': { '@_i': '1', ...look } } },
			...rest,
		};
	};
	return visit(math, '') as OmmlNode;
}
