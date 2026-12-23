import { decodeXmlPartText } from '../xml/decode';
import { NS } from '../xml/namespaces';
import { normalizeNamespaceUri } from '../xml/strict-namespace-map';
import { parseXml } from '../xml/xml';
import type { MergedPackages } from './merge-snapshots';
import { parseRelationships } from './relationships';

/** Reads a part of one package as XML; undefined when it is not there. */
export type PartReader = (path: string) => Promise<Element | undefined>;
/** What is wrong with a part, as one text for each fault, such as a missing footnote. */
export type PartFaults = (
	root: Element,
	path: string,
	read: PartReader,
) => Iterable<string> | Promise<Iterable<string>>;

const relsPath = (path: string) => path.replace(/([^/]+)$/u, '_rels/$1.rels');

function reader(zip: MergedPackages[number]): PartReader {
	const parts = new Map<string, Promise<Element | undefined>>();
	return (path) => {
		const known =
			parts.get(path) ??
			(async () => {
				const bytes = await zip.file(path)?.async('uint8array');
				return bytes && parseXml(decodeXmlPartText(bytes, true)).documentElement;
			})();
		parts.set(path, known);
		return known;
	};
}

async function relationshipsOf(zip: MergedPackages[number], path: string) {
	const rels = await zip.file(relsPath(path))?.async('uint8array');
	return parseRelationships(rels && decodeXmlPartText(rels, true));
}

/** The relationship ids a part uses. */
const usedRelationships = (root: Element): string[] =>
	[root, ...Array.from(root.getElementsByTagName('*'))].flatMap((element) =>
		Array.from(element.attributes)
			.filter(
				(attribute) =>
					normalizeNamespaceUri(attribute.namespaceURI ?? '') === NS.r && attribute.value,
			)
			.map((attribute) => attribute.value),
	);

/**
 * The faults of the parts in which a version was chosen that none of the three versions has. The
 * chosen text can name a picture, a footnote or a shape that the other version removed.
 */
export async function chosenPartIssues(
	packages: MergedPackages,
	paths: readonly string[],
	faults: PartFaults,
): Promise<string[]> {
	const readers = packages.map(reader);
	const issues: string[] = [];
	for (const path of paths) {
		const found = await Promise.all(
			packages.map(async (zip, at) => {
				const read = readers[at]!;
				const root = await read(path);
				if (!root) return new Set<string>();
				const relationships = await relationshipsOf(zip, path);
				return new Set([
					...usedRelationships(root)
						.filter((id) => !relationships.has(id))
						.map((id) => `relationship ${id} is missing`),
					...(await faults(root, path, read)),
				]);
			}),
		);
		for (const fault of found.pop()!)
			if (!found.some((own) => own.has(fault)))
				issues.push(`${path}: the chosen versions do not fit together, ${fault}`);
		// One id for two targets: what the chosen text means by it is no longer certain.
		const merged = await readers[3]!(path);
		const [local, remote] = await Promise.all(
			[packages[1], packages[2]].map((zip) => relationshipsOf(zip, path)),
		);
		for (const id of new Set(merged ? usedRelationships(merged) : [])) {
			const [left, right] = [local!.get(id), remote!.get(id)];
			if (left && right && (left.target !== right.target || left.type !== right.type))
				issues.push(`${path}: relationship ${id} has another target in each version`);
		}
	}
	return issues;
}
