/**
 * What a `VbaProjectModel` is made from, and the codec-facing helpers it uses. Kept apart from the
 * class so the published declarations of `ooxml-core/vba` never name the inlined codec's types:
 * the class's private constructor takes this state, and the area's readers and creators make a
 * model through `projectModel`.
 */
import {
	VbaError,
	encodeVbaText,
	type VbaModule as CodecModule,
	type VbaProject as CodecProject,
	type VbaReference as CodecReference,
} from '@christophervr/ole2/vba';
import { VbaModelError } from './errors';
import { sha256 } from '../digest/sha256';
import { sameBytes } from '../opc/diff-packages';
import type { VbaModelLimits } from './limits';
import type { VbaNameScope } from './names';
import type { VbaProjectModel } from './project';
import type { VbaHostProduct, VbaModuleKind, VbaReferenceInfo, VbaSignatureInfo } from './types';

/** Everything a project model is made from (see `read.ts` and `write.ts`). */
export interface VbaProjectState {
	readonly project: CodecProject;
	readonly host: VbaHostProduct;
	readonly limits: VbaModelLimits;
	readonly signature: VbaSignatureInfo;
	/** A project made here rather than read: it is new, so it counts as changed. */
	readonly created: boolean;
}

let construct: ((state: VbaProjectState) => VbaProjectModel) | undefined;

/** Called once by `VbaProjectModel` as its module is evaluated. */
export function provideProjectModel(make: (state: VbaProjectState) => VbaProjectModel): void {
	construct = make;
}

/** Makes a model; only this area's readers and creators call it. */
export function projectModel(state: VbaProjectState, source?: Uint8Array): VbaProjectModel {
	if (!construct)
		throw new Error('Import VbaProjectModel from ooxml-core/vba before reading a project.');
	const model = construct(state);
	if (source) original.set(model, sha256(source));
	return model;
}

// Hosts may regenerate from the loaded package on every save or adopt the last saved bytes.
// Keep only digests, without retaining another copy of the project or any document content.
const original = new WeakMap<VbaProjectModel, Uint8Array>();
const written = new WeakMap<VbaProjectModel, Uint8Array>();

export function matchesProjectSource(model: VbaProjectModel, bytes: Uint8Array): boolean {
	const hash = sha256(bytes);
	return [original.get(model), written.get(model)].some((known) => known && sameBytes(hash, known));
}

export function rememberSavedProject(model: VbaProjectModel, bytes: Uint8Array): void {
	written.set(model, sha256(bytes));
}

export const MODULE_KIND: Record<CodecModule['kind'], VbaModuleKind> = {
	procedural: 'standard',
	class: 'class',
	document: 'document',
	designer: 'form',
};

/** The host's type library, which every project of the host references implicitly. */
const HOST_LIBRARY: Record<VbaHostProduct, string> = {
	excel: 'Excel',
	word: 'Word',
	powerpoint: 'PowerPoint',
	visio: 'Visio',
};

export function referenceInfo(reference: CodecReference): VbaReferenceInfo {
	const name = reference.name ?? '';
	switch (reference.kind) {
		case 'registered':
			return { name, kind: 'registered', libid: reference.libid };
		case 'project':
			return { name, kind: 'project', libid: reference.libidAbsolute };
		case 'control':
			return { name, kind: 'control', libid: reference.libidTwiddled };
		default:
			return { name, kind: 'original', libid: reference.libidOriginal };
	}
}

/** The names a module name must not repeat (`except`, being renamed, left out). */
export function moduleNameScope(
	project: CodecProject,
	host: VbaHostProduct,
	except?: string,
): VbaNameScope {
	const skip = except?.toLowerCase();
	return {
		project: project.info.name,
		modules: project.modules
			.map((module) => module.name)
			.filter((name) => name.toLowerCase() !== skip),
		// The VBA library and the host's own are referenced without a dir record.
		references: [
			'VBA',
			HOST_LIBRARY[host],
			...project.references.flatMap((reference) => (reference.name ? [reference.name] : [])),
		],
	};
}

const reversible = new WeakSet<NonNullable<CodecModule['originalSource']>>();

/** Some legacy byte sequences decode to the same Unicode string. An edit
 * rewrites the entire stream, including attributes and untouched procedures. */
export function requireEditableSource(module: CodecModule, codePage: number): void {
	const original = module.originalSource;
	if (!original || reversible.has(original)) return;
	if (
		original.codePage !== codePage ||
		!sameBytes(original.bytes, encodeVbaText(original.text, codePage))
	)
		throw new VbaModelError(
			'unencodable-text',
			`Editing ${module.name} would change unrelated source bytes in code page ${codePage}.`,
		);
	reversible.add(original);
}

/** Checks a module's new source against the limits and the project's code page. */
export function checkModuleSource(
	project: CodecProject,
	limits: VbaModelLimits,
	source: string,
	replacing: CodecModule | undefined,
): void {
	if (source.length > limits.maxModuleChars)
		throw new VbaModelError(
			'limit-exceeded',
			`A module holds at most ${limits.maxModuleChars} characters.`,
		);
	let total = source.length;
	for (const module of project.modules) if (module !== replacing) total += module.source.length;
	if (total > limits.maxTotalChars)
		throw new VbaModelError(
			'limit-exceeded',
			`A project holds at most ${limits.maxTotalChars} characters of code.`,
		);
	try {
		if (replacing && replacing.source !== source)
			requireEditableSource(replacing, project.info.codePage);
		encodeVbaText(source, project.info.codePage);
	} catch (error) {
		throw codecError(error);
	}
}

/** A codec error as the model's own. */
export function codecError(error: unknown): unknown {
	if (!(error instanceof VbaError)) return error;
	switch (error.code) {
		case 'unencodable-text':
			return new VbaModelError(
				'unencodable-text',
				`${error.message}: the project stores its code in that code page.`,
			);
		case 'limit-exceeded':
			return new VbaModelError('limit-exceeded', error.message);
		default:
			return new VbaModelError('invalid-argument', error.message);
	}
}
