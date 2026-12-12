/**
 * The VBA project of a loaded deck, read through the shared `opc/vba` inspection. A trusted
 * project (related from the presentation part of a macro-enabled package) is kept as bytes with
 * its related parts so a save can write it back; a project the content type does not declare is
 * described but never kept as runnable. Nothing here parses or runs the project.
 */
import type JSZip from 'jszip';
import { contentTypeForPart, parseContentTypes } from '../../../../opc/content-types';
import { parseRelationships, relationshipsPartFor } from '../../../../opc/relationships';
import type { VbaEditNotice } from '../../../../opc/vba-edit-plan';
import { showsVba, type VbaSigns } from '../../../../opc/vba-sign';
import { readPartText } from './load-part-reader';
import type { VbaDescriptor } from '../../../../opc/vba-part';
import { officeMainType } from '../../../../opc/vba-content-types';
import type { PptxSaveFormat } from '../types';

export interface PptxVbaState {
	format: PptxSaveFormat | undefined;
	descriptor: VbaDescriptor | undefined;
	/** The trusted project's ZIP item, when it is kept. */
	part: string | undefined;
	bytes: Uint8Array | null;
	/** Data and signature parts and the project's relationships, byte for byte. */
	related: Map<string, Uint8Array>;
}

/** The part a deck is loaded from; its macros are trusted only when it is the package's main part. */
const PRESENTATION = 'ppt/presentation.xml';

/**
 * The presentation part's content type and relationships and the root relationships, parsed (so
 * character references are resolved as Office resolves them), read through the load's part cache.
 */
export async function readPresentationVbaSigns(zip: JSZip): Promise<VbaSigns> {
	const types = parseContentTypes(await readPartText(zip, '[Content_Types].xml'));
	const rels = parseRelationships(await readPartText(zip, relationshipsPartFor(PRESENTATION)));
	return {
		mainPart: PRESENTATION,
		mainType: contentTypeForPart(types, PRESENTATION),
		declaredTypes: [...types.defaults.values(), ...types.overrides.values()],
		relationships: [...rels.values()],
		root: [...parseRelationships(await readPartText(zip, '_rels/.rels')).values()],
		names: Object.keys(zip.files),
	};
}

/** Reads the deck's macros; a deck without a sign of them reads (and loads `opc/vba`) nothing. */
export async function readPptxVbaState(zip: JSZip): Promise<PptxVbaState> {
	const signs = await readPresentationVbaSigns(zip);
	const type = officeMainType(signs.mainType);
	const state: PptxVbaState = {
		format: type?.product === 'powerpoint' ? (type.extension as PptxSaveFormat) : undefined,
		descriptor: undefined,
		part: undefined,
		bytes: null,
		related: new Map(),
	};
	if (!showsVba(signs)) return state;
	const { inspectVbaPackage, vbaDescriptor, zipPackageReader } =
		await import('../../../../opc/vba');
	const info = await inspectVbaPackage(zipPackageReader(zip), PRESENTATION);
	state.descriptor = vbaDescriptor(info);
	const file = info.partName ? zip.file(info.partName) : null;
	// Only the trusted project is kept, whatever its part is called.
	if (!info.trusted || !info.partName || !file) return state;
	state.part = info.partName;
	state.bytes = new Uint8Array(await file.async('uint8array'));
	for (const path of [...info.relatedParts, relationshipsPartFor(info.partName)]) {
		const related = zip.file(path);
		if (related) state.related.set(path, new Uint8Array(await related.async('uint8array')));
	}
	return state;
}

/**
 * Replaces, adds (bytes) or removes (`null`) the project in the deck's package through the
 * shared transform (`opc/vba`, loaded only here), which drops the project's signatures and
 * switches the presentation content type.
 */
export async function applyPptxVbaProject(
	zip: JSZip,
	project: Uint8Array | null,
): Promise<readonly VbaEditNotice[]> {
	const vba = await import('../../../../opc/vba');
	const edit = await vba.planVbaProjectEdit(vba.zipPackageReader(zip), project, {
		mainPart: PRESENTATION,
	});
	vba.applyVbaEditToZip(zip, edit);
	return edit.notices;
}

/** Update only the staged copy. A failed save leaves the handler's current
 * ribbon and the module names in its project in agreement. */
export async function updatePresentationCallbacks(zip: JSZip, names: ReadonlyMap<string, string>) {
	const { ribbonCallbackEdits } = await import('../../../../opc/ribbon-callbacks');
	const { zipPackageReader } = await import('../../../../opc/vba');
	const edits = await ribbonCallbackEdits(zipPackageReader(zip), names);
	for (const [name, { xml }] of edits) zip.file(name, xml, { createFolders: false });
}
