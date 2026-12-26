// The formats and conditional formats a report keeps for parts of itself. The file names the parts by
// field and item indexes, which every edit can renumber, so the model names them by field and item.
import { NS, children, elements, first, type XmlElement } from '../../xml/index';
import type {
	CellValue,
	PivotFormatArea,
	PivotFormatReference,
	PivotConditionalFormat,
	PivotFormat,
	PivotTable,
} from '../model';
import { att } from '../read/xml-util';
import { VALUES_REFERENCE } from './values-axis';

const REVISION = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision';
const AREA =
	'type dataOnly labelOnly grandRow grandCol cacheIndex outline offset collapsedLevelsAreSubtotals axis fieldPosition';
const REFERENCE =
	'selected defaultSubtotal sumSubtotal countASubtotal avgSubtotal maxSubtotal minSubtotal productSubtotal countSubtotal stdDevSubtotal stdDevPSubtotal varSubtotal varPSubtotal';

/** The attributes of `node` in `names`; one of the `read` ones is left to the caller, any other is refused. */
function attributesOf(node: XmlElement, names: string, read = ''): Record<string, string> {
	const known = names.split(' ');
	const own = read.split(' ');
	const out: Record<string, string> = {};
	for (let i = 0; i < node.attributes.length; i++) {
		const { name, namespaceURI, localName, value } = node.attributes.item(i)!;
		if (name.startsWith('xmlns') || (namespaceURI === REVISION && localName === 'uid')) continue;
		if (known.includes(name)) out[name] = value;
		// These name items by where they are now; nothing here can follow them.
		else if (['byPosition', 'relative'].includes(name) && ['0', 'false'].includes(value)) continue;
		else if (!own.includes(name)) throw new Error('Unsupported PivotTable area');
	}
	return out;
}

/** The only child elements of `node`, all named `name`. */
function only(node: XmlElement, name: string): XmlElement[] {
	const list = elements(node);
	if (list.some((child) => child.localName !== name || child.namespaceURI !== NS.x))
		throw new Error('Unsupported PivotTable area');
	return list;
}

const index = (raw: string | undefined): number =>
	raw !== undefined && /^\d{1,10}$/.test(raw) ? Number(raw) : NaN;

export function readPivotAreas(
	root: XmlElement,
	tableFields: readonly XmlElement[],
	/** The names of the source and group fields. */
	names: readonly string[],
	/** What `item/@x` of each of those fields means. */
	cached: readonly (readonly CellValue[])[],
	measures: number,
): Pick<PivotTable, 'formats' | 'conditionalFormats'> {
	const listed = new Map<number, (CellValue | undefined)[]>();
	const itemsOf = (field: number): (CellValue | undefined)[] => {
		let items = listed.get(field);
		if (!items) {
			const list = first(tableFields[field], 'items', NS.x);
			items = (list ? children(list, 'item', NS.x) : []).map((item) =>
				att(item, 'x') === undefined ? undefined : cached[field]?.[index(att(item, 'x'))],
			);
			listed.set(field, items);
		}
		return items;
	};
	const readReference = (node: XmlElement, viaCache: boolean): PivotFormatReference => {
		const field = index(att(node, 'field'));
		const attributes = attributesOf(node, REFERENCE, 'field count');
		const positions = only(node, 'x').map((x) => index(att(x, 'v') ?? '0'));
		if (field === VALUES_REFERENCE) {
			if (positions.some((at) => !(at < measures))) throw new Error('Unsupported PivotTable area');
			return { attributes, ...(positions.length ? { measures: positions } : {}) };
		}
		const name = names[field];
		const values = viaCache ? cached[field] : itemsOf(field);
		if (name === undefined) throw new Error('Unsupported PivotTable area');
		const items = positions.map((at): CellValue => {
			const value = values?.[at];
			if (value === undefined) throw new Error('Unsupported PivotTable area');
			return value;
		});
		return { field: name, attributes, ...(items.length ? { items } : {}) };
	};
	const readArea = (node: XmlElement): PivotFormatArea => {
		const attributes = attributesOf(node, AREA, 'field');
		const [list, more] = only(node, 'references');
		const at = att(node, 'field');
		const field = at === undefined ? undefined : at === '-2' ? null : names[index(at)];
		if (more || (at !== undefined && field === undefined))
			throw new Error('Unsupported PivotTable area');
		const viaCache = ['1', 'true'].includes(attributes['cacheIndex'] ?? '');
		const references = list ? only(list, 'reference').map((r) => readReference(r, viaCache)) : [];
		return {
			...(field !== undefined ? { field } : {}),
			attributes,
			...(references.length ? { references } : {}),
		};
	};
	const looks = first(root, 'formats', NS.x);
	const formats = (looks ? only(looks, 'format') : []).map((node): PivotFormat => {
		const [area, more] = only(node, 'pivotArea');
		if (!area || more) throw new Error('Unsupported PivotTable area');
		return { attributes: attributesOf(node, 'action dxfId'), area: readArea(area) };
	});
	const rules = first(root, 'conditionalFormats', NS.x);
	const conditionalFormats = (rules ? only(rules, 'conditionalFormat') : []).map(
		(node): PivotConditionalFormat => {
			const [list, more] = only(node, 'pivotAreas');
			const priority = index(att(node, 'priority'));
			if (!list || more || !(priority > 0)) throw new Error('Unsupported PivotTable area');
			return {
				priority,
				attributes: attributesOf(node, 'scope type', 'priority'),
				areas: only(list, 'pivotArea').map(readArea),
			};
		},
	);
	return {
		...(formats.length ? { formats } : {}),
		...(conditionalFormats.length ? { conditionalFormats } : {}),
	};
}
