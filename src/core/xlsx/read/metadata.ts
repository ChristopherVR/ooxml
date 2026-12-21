// Cell metadata (`xl/metadata.xml`): which `cm` indices mark dynamic-array formulas.
import { parseXml, type XmlElement } from '../../xml/index';
import { att, xChildren, xFirst } from './xml-util';

/** The `metadataType` name Excel uses for dynamic-array properties. */
export const DYNAMIC_ARRAY_TYPE = 'XLDAPR';

/**
 * The one-based `cm` values (cell metadata block indices) that mark a dynamic-array formula:
 * blocks whose record points at an `XLDAPR` future-metadata entry with `fDynamic="1"`.
 */
export function parseDynamicArrayMetadata(xml: string | undefined): Set<number> {
	const out = new Set<number>();
	if (!xml) return out;
	let root: XmlElement | null;
	try {
		root = parseXml(xml).documentElement;
	} catch {
		return out;
	}
	if (!root) return out;
	const typeList = xFirst(root, 'metadataTypes');
	const cells = xFirst(root, 'cellMetadata');
	const future = xChildren(root, 'futureMetadata').find(
		(f) => att(f, 'name') === DYNAMIC_ARRAY_TYPE,
	);
	if (!typeList || !cells || !future) return out;
	const types = xChildren(typeList, 'metadataType').map((t) => att(t, 'name') ?? '');
	const dynamic = xChildren(future, 'bk').map((bk) => {
		const props = bk.getElementsByTagNameNS('*', 'dynamicArrayProperties')[0];
		const flag = props?.getAttribute('fDynamic');
		return flag === '1' || flag === 'true';
	});
	xChildren(cells, 'bk').forEach((bk, index) => {
		for (const rc of xChildren(bk, 'rc')) {
			const type = types[Number(att(rc, 't')) - 1];
			if (type === DYNAMIC_ARRAY_TYPE && dynamic[Number(att(rc, 'v'))]) out.add(index + 1);
		}
	});
	return out;
}
