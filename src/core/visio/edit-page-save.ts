import { openEditablePackage, verifyPageRewrite, writeEditedPackage } from './edit-package';
import { serializeEditedXml } from './edit-text';
import { fail, type VisioPackageLimits } from './package-common';
import { visioXml } from './parts';

/** Save a page of an opened package, with its relationships where they changed, and prove the result. */
export async function savePageParts(
	path: string,
	parts: Map<string, Uint8Array>,
	/** The changed parts by name: the page itself, and those that belong to it. */
	dirty: ReadonlyMap<string, Element>,
	limits: VisioPackageLimits,
	maxOutput: number,
	deadline: number,
	check: () => void,
): Promise<{ bytes: Uint8Array; changedParts: string[] }> {
	let total = [...parts.values()].reduce((sum, part) => sum + part.length, 0);
	let nodes = 0;
	if (new Set([...parts.keys(), ...dirty.keys()]).size > limits.maxEntries)
		fail('LIMIT_ENTRIES', 'The edit exceeds the package entry limit.');
	for (const [name, xml] of dirty) {
		const serialized = serializeEditedXml(xml, limits, check);
		nodes += serialized.nodes;
		if (nodes > limits.maxTotalXmlNodes)
			fail('LIMIT_XML_TOTAL', 'Edited XML node total exceeds limit.');
		total += serialized.bytes.length - (parts.get(name)?.length ?? 0);
		if (total > limits.maxTotalBytes) fail('LIMIT_TOTAL', 'Edited package total exceeds limit.');
		parts.set(name, serialized.bytes);
	}
	const output = await writeEditedPackage(parts, maxOutput, deadline, check);
	const known = verifyPageRewrite(output, parts, new Set([path]), dirty, limits, check);
	if (!known) {
		const verified = await openEditablePackage(
			output,
			{ ...limits, maxInputBytes: maxOutput, maxRuntimeMs: Math.max(1, deadline - Date.now()) },
			check,
		);
		await visioXml(verified.pkg, path, 'PageContents');
	}
	return { bytes: output, changedParts: [...dirty.keys()] };
}
