// Word 97-2003 binary .doc: the ole2 reader (`readDocModel`) yields the document as a block tree,
// which is converted to a WordprocessingML package (`legacy-doc/`) and opened by the normal .docx
// reader. The loaded document is therefore the same model a .docx gives. `save()` keeps the
// binary .doc format (plain text and supported direct formatting edits). `saveDocx()` writes the full
// model as a .docx through the normal writer.
import { readDocFib, readFcLcbAt } from '@christophervr/ole2/ole-document-doc-fib';
import { readDocModel } from '@christophervr/ole2/doc-model';
import { parseOle2 } from '@christophervr/ole2/ole2-parser-read';
import { ENTRY_TYPE_STORAGE } from '@christophervr/ole2/ole2-parser-types';
import type { DocumentModel, LoadedDocument } from '../model';
import type { DocxLoadLimits } from '../package-limits';
import { loadDocx } from '../parse';
import { binaryDocSaver } from './legacy-doc/binary-save';
import { LegacyDocError } from './legacy-doc/error';
import { EmbeddedObjects } from './legacy-doc/objects';
import { buildDocxPackage } from './legacy-doc/package';

export { LegacyDocError };

/** The standing notice every loaded .doc carries. */
export const LEGACY_DOC_NOTICE =
	'This Word 97-2003 document was converted when it was opened. Save a .docx copy for changes beyond supported paragraph text and direct formatting edits. Revision marks, form-field data, macros, document protection and line numbering are not converted.';

function toBytes(input: Uint8Array | ArrayBuffer): Uint8Array {
	return input instanceof Uint8Array ? new Uint8Array(input) : new Uint8Array(input.slice(0));
}

/** [MS-DOC] 2.5.6 FibRgFcLcb97. StwUser (60) can contain Sign or SigAgile,
 * and Cmds (24) can bind commands to procedures. Leave both kinds of
 * document to the converted-copy path until the codec can update them. */
function canEditProject(word: Uint8Array, streams: string[]): boolean {
	try {
		const fib = readDocFib(word);
		return (
			fib.nFib >= 0xc1 &&
			fib.fibRgFcLcbCount > 60 &&
			!streams.some((name) => /^_(?:xml)?signatures$/i.test(name)) &&
			readFcLcbAt(word, fib, 60).lcb === 0 &&
			readFcLcbAt(word, fib, 24).lcb === 0
		);
	} catch {
		return false;
	}
}

/** Load Word 97-2003 binary .doc. `save()` keeps the .doc format; `saveDocx()` saves the full model. */
export async function loadLegacyDoc(
	input: Uint8Array | ArrayBuffer,
	limits: DocxLoadLimits = {},
): Promise<LoadedDocument> {
	const { maxDocParagraphs: max } = limits;
	const original = toBytes(input);
	let streams: string[] = [];
	let objects: EmbeddedObjects | undefined;
	let hasMacros = false;
	let wordDocument: Uint8Array | null = null;
	try {
		const parsed = parseOle2(
			original.buffer.slice(
				original.byteOffset,
				original.byteOffset + original.byteLength,
			) as ArrayBuffer,
		);
		const root = parsed.entries.filter((entry) => entry.path?.length === 1);
		streams = root.map((entry) => entry.name);
		hasMacros = root.some(
			(entry) => entry.type === ENTRY_TYPE_STORAGE && entry.name.toLowerCase() === 'macros',
		);
		if (root.some((entry) => entry.name.toLowerCase() === 'objectpool'))
			objects = new EmbeddedObjects(parsed);
		wordDocument = parsed.getStreamByPath(['WordDocument']) ?? null;
	} catch (error) {
		throw new LegacyDocError(
			`Invalid or truncated OLE compound file: ${error instanceof Error ? error.message : 'parse failed'}`,
		);
	}
	if (streams.includes('EncryptionInfo') || streams.includes('EncryptedPackage')) {
		throw new LegacyDocError(
			'This is a password-protected .docx, not a legacy .doc: open it with loadDocument and its password.',
		);
	}
	if (wordDocument) {
		try {
			readDocFib(wordDocument);
		} catch (error) {
			// The shared FIB reader rejects encryption before stream unwrapping.
			if (error instanceof Error && error.message === 'Encrypted or obfuscated Word document')
				throw new LegacyDocError('Encrypted legacy Word documents are not supported.');
			// Other malformed FIBs retain the existing unsupported-document diagnostic below.
		}
	}
	let docModel;
	try {
		docModel = readDocModel(
			original,
			max === undefined ? undefined : { maxParagraphs: max, maxCells: max },
		);
	} catch (error) {
		throw new LegacyDocError(
			`The legacy Word document is too large or too complex to open: ${error instanceof Error ? error.message : 'limit exceeded'}`,
		);
	}
	if (!docModel) {
		throw new LegacyDocError(
			streams.includes('WordDocument')
				? 'Unsupported or malformed legacy Word document.'
				: 'OLE file does not contain a legacy Word document.',
		);
	}
	const converted = await buildDocxPackage(docModel, objects);
	let macroPackage: Uint8Array | undefined;
	let editableProject: Uint8Array | undefined;
	if (hasMacros && wordDocument) {
		try {
			const { legacyVbaProject } = await import('../../vba/legacy');
			const project = legacyVbaProject(original, 'word');
			if (project) {
				const { setVbaProjectInPackage } = await import('../../opc/vba');
				macroPackage = (await setVbaProjectInPackage(converted.bytes, project.bytes)).bytes;
				if (!project.locked && canEditProject(wordDocument, streams))
					editableProject = project.bytes;
			}
		} catch {
			// The binary save still owns the original. Never replace a broken project with a new one.
		}
	}
	const loaded = await loadDocx(macroPackage ?? converted.bytes, { limits });
	loaded.model.warnings.unshift(
		macroPackage
			? 'This Word 97-2003 document was converted with its VBA project. Save a .docm copy and keep the original. Legacy macro bindings and signatures, revision marks, form-field data, document protection and line numbering are not converted.'
			: LEGACY_DOC_NOTICE,
	);
	if (hasMacros && !macroPackage)
		loaded.model.warnings.unshift(
			'The legacy macro storage could not be converted safely. The .docx copy excludes macros. Keep the original .doc file.',
		);
	for (const warning of converted.warnings) loaded.model.warnings.push(warning);
	for (const warning of docModel.warnings) loaded.model.warnings.push(`Legacy .doc: ${warning}`);
	const saveBinary = binaryDocSaver(original, loaded.model, docModel.body.blocks);
	const source = editableProject;
	return {
		...loaded,
		binarySource: 'doc',
		requiresConversionCopy: true,
		...(hasMacros ? { requiresMacroCopy: true } : {}),
		...(macroPackage ? { convertedVbaPackage: () => macroPackage!.slice() } : {}),
		...(source && {
			async saveBinaryWithVba(
				model: DocumentModel,
				project: import('../../vba/project').VbaProjectModel,
			) {
				const revision = project.editRevision;
				const copy = await saveBinary(model);
				const { replaceLegacyProject } = await import('../../vba/legacy-copy');
				if (revision !== project.editRevision)
					throw new LegacyDocError('The VBA project changed while saving the Word document.');
				return replaceLegacyProject(copy, source, project, 'word');
			},
		}),
		async save(model = loaded.model, pendingMedia, options) {
			if (
				pendingMedia?.size ||
				options?.vbaProject !== undefined ||
				options?.wordVbaData !== undefined ||
				options?.packageKind !== undefined
			)
				throw new LegacyDocError('Use saveDocx to save media or VBA changes in a converted copy.');
			return saveBinary(model);
		},
		saveDocx: (model = loaded.model, pendingMedia, options) =>
			loaded.save(model, pendingMedia, options),
	};
}
