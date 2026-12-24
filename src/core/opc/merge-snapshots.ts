import { mergeXmlThreeWay } from '../xml/merge-three-way';
import { decodeXmlPartText } from '../xml/decode';
import type { MergeChoices, MergeOverlap } from '../text/merge-overlap';
import { coreProperties } from './merge-core-properties';
import { openZip } from './zip-limits';
import { isSignaturePart } from './signature/detection';
import { parseRelationships, resolvePartPath } from './relationships';

export type SnapshotMergeResult =
	| { status: 'merged'; bytes: Uint8Array }
	| {
			status: 'unresolved';
			issues: readonly string[];
			/**
			 * Every place that needs a decision, when a version can be chosen for each of them. Absent
			 * when anything else stopped the merge: then only whole files can be chosen.
			 */
			overlaps?: readonly MergeOverlap[];
	  };
export interface SnapshotMergeOptions {
	/** The version to take at each overlap an earlier merge of these files reported, by its id. */
	choices?: MergeChoices | undefined;
}
export interface PartMergeInput {
	path: string;
	base?: Uint8Array;
	local?: Uint8Array;
	remote?: Uint8Array;
}
export type PartMergeResult =
	| {
			status: 'merged';
			bytes: Uint8Array | undefined;
			/** The overlaps for which a version was chosen, if there were any. */
			overlaps?: readonly MergeOverlap[];
	  }
	| {
			status: 'unresolved';
			issues: readonly string[];
			overlaps?: readonly MergeOverlap[];
	  };
export interface OpcMergeOptions {
	mergePart?: (input: PartMergeInput) => PartMergeResult | Promise<PartMergeResult>;
}
const equal = (a: Uint8Array | undefined, b: Uint8Array | undefined) =>
	a === b ||
	Boolean(a && b && a.length === b.length && a.every((value, index) => value === b[index]));
const encoder = new TextEncoder();

function manifestKey(element: Element): string | undefined {
	const attribute =
		element.localName === 'Relationship'
			? 'Id'
			: element.localName === 'Override'
				? 'PartName'
				: element.localName === 'Default'
					? 'Extension'
					: undefined;
	return attribute ? (element.getAttribute(attribute) ?? undefined) : undefined;
}

function mergeManifest(input: PartMergeInput): PartMergeResult | undefined {
	const { path, base, local, remote } = input;
	if (!base || !local || !remote) return undefined;
	if (!path.endsWith('.rels') && path !== '[Content_Types].xml' && path !== coreProperties.path)
		return undefined;
	try {
		const result = mergeXmlThreeWay(
			decodeXmlPartText(base, true),
			decodeXmlPartText(local, true),
			decodeXmlPartText(remote, true),
			{
				...(path === coreProperties.path ? coreProperties.options : { keyElement: manifestKey }),
			},
		);
		return result.status === 'merged'
			? { status: 'merged', bytes: encoder.encode(result.xml) }
			: result;
	} catch {
		return { status: 'unresolved', issues: [`${path}: invalid metadata XML`] };
	}
}

/** Return an existing revision intact when there is no divergent edit. A one-sided
 * downgrade or removal of macro parts still needs an explicit recovery decision. */
export async function unchangedBranch(
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	checkBindings?: (base: Uint8Array, merged: Uint8Array) => Promise<string | undefined>,
): Promise<SnapshotMergeResult | undefined> {
	const same = equal(local, remote);
	const chosen = same || equal(base, remote) ? local : equal(base, local) ? remote : undefined;
	if (!chosen) return undefined;
	if (!same || !equal(base, chosen)) {
		const { macroMergeIssue } = await import('./vba-merge');
		const issue = await macroMergeIssue(base, base, chosen, chosen, checkBindings);
		if (issue) return { status: 'unresolved', issues: [issue] };
	}
	return { status: 'merged', bytes: Uint8Array.from(chosen) };
}

/** Three-way OPC part preservation. A product must explicitly resolve any double-edited content. */
export async function mergeOpcSnapshots(
	baseBytes: Uint8Array,
	localBytes: Uint8Array,
	remoteBytes: Uint8Array,
	options: OpcMergeOptions = {},
): Promise<SnapshotMergeResult> {
	const existing = await unchangedBranch(baseBytes, localBytes, remoteBytes);
	if (existing) return existing;
	try {
		const [base, local, remote] = await Promise.all([
			openZip(baseBytes, { label: 'Merge' }),
			openZip(localBytes, { label: 'Merge' }),
			openZip(remoteBytes, { label: 'Merge' }),
		]);
		const paths = [
			...new Set(
				[base, local, remote].flatMap((zip) =>
					Object.keys(zip.files).filter((path) => !zip.files[path]!.dir),
				),
			),
		].sort();
		if (paths.some(isSignaturePart))
			return {
				status: 'unresolved',
				issues: ['Signed packages require explicit signature handling before merging'],
			};
		const issues: string[] = [];
		const overlaps: MergeOverlap[] = [];
		let isWhole = false;
		for (const path of paths) {
			const [b, l, r] = await Promise.all(
				[base, local, remote].map((zip) => zip.file(path)?.async('uint8array')),
			);
			let chosen: Uint8Array | undefined;
			if (equal(l, r) || equal(b, r)) chosen = l;
			else if (equal(b, l)) chosen = r;
			else {
				const input: PartMergeInput = {
					path,
					...(b ? { base: b } : {}),
					...(l ? { local: l } : {}),
					...(r ? { remote: r } : {}),
				};
				const result = mergeManifest(input) ?? (await options.mergePart?.(input));
				if (!result || result.status === 'unresolved') {
					issues.push(...(result?.issues ?? [`${path}: both versions changed the same part`]));
					if (result?.overlaps) overlaps.push(...result.overlaps);
					else isWhole = true;
					continue;
				}
				// Settled ones too: while another part still needs a choice, all are asked for again.
				if (result.overlaps) overlaps.push(...result.overlaps);
				chosen = result.bytes;
			}
			if (chosen) remote.file(path, chosen);
			else remote.remove(path);
		}
		if (issues.length) return { status: 'unresolved', issues, ...(isWhole ? {} : { overlaps }) };
		for (const path of Object.keys(remote.files).filter((name) => name.endsWith('.rels'))) {
			const source =
				path === '_rels/.rels' ? '' : path.replace(/(^|\/)_rels\/([^/]+)\.rels$/u, '$1$2');
			for (const relation of parseRelationships(
				decodeXmlPartText(await remote.file(path)!.async('uint8array'), true),
			).values()) {
				if (relation.mode === 'External') continue;
				const target = resolvePartPath(source, relation.target.split('#')[0] ?? '');
				if (!remote.file(target) && !remote.file(decodeURIComponent(target)))
					issues.push(`${path}: merged relationship target is missing`);
			}
		}
		if (issues.length) return { status: 'unresolved', issues };
		const bytes = await remote.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
		const { macroMergeIssue } = await import('./vba-merge');
		const issue = await macroMergeIssue(baseBytes, localBytes, remoteBytes, bytes);
		return issue ? { status: 'unresolved', issues: [issue] } : { status: 'merged', bytes };
	} catch {
		return { status: 'unresolved', issues: ['Invalid or oversized Office package'] };
	}
}
