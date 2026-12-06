/**
 * The VBA project of a loaded deck, read through the shared `opc/vba` inspection. A trusted
 * project (related from the presentation part of a macro-enabled package) is kept as bytes with
 * its related parts so a save can write it back; a project the content type does not declare is
 * described but never kept as runnable. Nothing here parses or runs the project.
 */
import type JSZip from 'jszip';
import { relationshipsPartFor } from '../../../../opc/relationships';
import type { VbaEditNotice } from '../../../../opc/vba-edit-plan';
import { isVbaProjectPartName } from '../../../../opc/vba-sign';
import { readPartText } from './load-part-reader';
import type { VbaDescriptor } from '../../../../opc/vba-part';

export interface PptxVbaState {
	descriptor: VbaDescriptor | undefined;
	/** The trusted project's ZIP item, when it is kept. */
	part: string | undefined;
	bytes: Uint8Array | null;
	/** Data and signature parts and the project's relationships, byte for byte. */
	related: Map<string, Uint8Array>;
}

/**
 * Whether the deck shows a sign of macros: a macro-enabled type, a project relationship (in any
 * mode, to a part of any name) or a part named like a project. Only then is `opc/vba` loaded.
 */
async function mayHoldMacros(zip: JSZip): Promise<boolean> {
	if (Object.keys(zip.files).some(isVbaProjectPartName)) return true;
	for (const name of ['[Content_Types].xml', 'ppt/_rels/presentation.xml.rels']) {
		// Through the load's part cache, so the load inflates neither part twice.
		const text = await readPartText(zip, name);
		if (text && /macroenabled|vbaProject/iu.test(text)) return true;
	}
	return false;
}

/** Reads the deck's macros; a deck without a sign of them reads (and loads `opc/vba`) nothing. */
export async function readPptxVbaState(zip: JSZip): Promise<PptxVbaState> {
	const state: PptxVbaState = {
		descriptor: undefined,
		part: undefined,
		bytes: null,
		related: new Map(),
	};
	if (!(await mayHoldMacros(zip))) return state;
	const { inspectVbaPackage, vbaDescriptor, zipPackageReader } =
		await import('../../../../opc/vba');
	const info = await inspectVbaPackage(zipPackageReader(zip));
	state.descriptor = vbaDescriptor(info);
	const file = info.partName ? zip.file(info.partName) : null;
	// Only the trusted project is kept, whatever its part is called.
	if (!info.trusted || !info.partName || !file) return state;
	state.part = info.partName;
	state.bytes = await file.async('uint8array');
	for (const path of [...info.relatedParts, relationshipsPartFor(info.partName)]) {
		const related = zip.file(path);
		if (related) state.related.set(path, await related.async('uint8array'));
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
	const edit = await vba.planVbaProjectEdit(vba.zipPackageReader(zip), project);
	vba.applyVbaEditToZip(zip, edit);
	return edit.notices;
}
