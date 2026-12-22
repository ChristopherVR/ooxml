// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Saves the building blocks added to or deleted from the document's glossary part, which
// `glossary-document.ts` reads.
import type JSZip from 'jszip';
import { createOfficeGuid } from '../crypto/uuid';
import { bindSaveEnvironment, saveEnvironmentOf } from '../opc/reproducible';
import {
	GLOSSARY_PART,
	GLOSSARY_RELATIONSHIP,
	glossaryEntryKey,
	partKey,
	type GlossaryEntry,
} from './glossary-document';
import { withGlossaryLists } from './glossary-lists';
import type { DocumentModel } from './model';
import { RelationshipAllocator } from './relationship-allocator';
import { applyBlocks } from './write';
import {
	buildXml,
	children,
	first,
	makeW,
	parseXml,
	WORD_NS,
	type XmlDocument,
	type XmlElement,
} from './xml';
import { ensureContentTypeOverride, ensureDocumentRelationship } from './zip-parts';

const GLOSSARY_CONTENT_TYPE =
	'application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml';

function docPartElement(doc: XmlDocument, entry: GlossaryEntry): XmlElement {
	const part = makeW(doc, 'docPart');
	const properties = makeW(doc, 'docPartPr');
	const valued = (local: string, value: string) => {
		const element = makeW(doc, local);
		element.setAttributeNS(WORD_NS, 'w:val', value);
		return element;
	};
	properties.appendChild(valued('name', entry.name));
	const category = makeW(doc, 'category');
	category.appendChild(valued('name', entry.category));
	category.appendChild(valued('gallery', entry.gallery));
	properties.appendChild(category);
	const types = makeW(doc, 'types');
	types.appendChild(valued('type', entry.gallery === 'autoTxt' ? 'normal' : 'bbPlcHdr'));
	properties.appendChild(types);
	const behaviors = makeW(doc, 'behaviors');
	behaviors.appendChild(valued('behavior', 'content'));
	properties.appendChild(behaviors);
	if (entry.description) properties.appendChild(valued('description', entry.description));
	properties.appendChild(valued('guid', createOfficeGuid(saveEnvironmentOf(doc).ids)));
	part.appendChild(properties);
	const body = makeW(doc, 'docPartBody');
	const allocator = new RelationshipAllocator([]);
	applyBlocks(doc, body, entry.blocks, [], allocator, 9360);
	if (allocator.newRelationships.length)
		throw new Error(
			'A building block cannot hold links, notes or pictures: the glossary part has no relationships for them.',
		);
	part.appendChild(body);
	return part;
}

const EMPTY_GLOSSARY = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:glossaryDocument xmlns:w="${WORD_NS}"><w:docParts/></w:glossaryDocument>`;

/**
 * Writes the entries added or deleted since the document was loaded: new `w:docPart`s are appended
 * (the part, its content type and its relationship are created when the document has none), and
 * deleted ones are removed. Every other entry and part is kept byte for byte.
 */
export async function writeGlossaryEntries(
	zip: JSZip,
	model: DocumentModel,
	base: DocumentModel | undefined,
): Promise<void> {
	const now = model.glossary ?? [];
	const before = base?.glossary ?? [];
	const kept = new Set(now.filter((entry) => entry.loaded).map(glossaryEntryKey));
	const removed = before.filter((entry) => !kept.has(glossaryEntryKey(entry)));
	const added = now.filter((entry) => !entry.loaded);
	if (!removed.length && !added.length) return;
	const partName = model.glossaryPart ?? GLOSSARY_PART;
	const file = zip.file(partName);
	const doc = bindSaveEnvironment(
		parseXml(file ? await file.async('string') : EMPTY_GLOSSARY),
		saveEnvironmentOf(zip),
	);
	let parts = first(doc.documentElement, 'docParts');
	if (!parts) {
		parts = makeW(doc, 'docParts');
		doc.documentElement.appendChild(parts);
	}
	const dropped = new Set(removed.map(glossaryEntryKey));
	for (const part of children(parts, 'docPart')) {
		const key = partKey(part);
		if (key !== undefined && dropped.has(key)) parts.removeChild(part);
	}
	const present = new Set(
		children(parts, 'docPart').flatMap((part) => {
			const key = partKey(part);
			return key === undefined ? [] : [key];
		}),
	);
	const blocks = await withGlossaryLists(
		zip,
		partName,
		added.map((entry) => entry.blocks),
		model.numberingCatalog,
	);
	for (const [index, entry] of added.entries()) {
		// Saving a selection under a name already in the gallery replaces that entry.
		if (present.has(glossaryEntryKey(entry)))
			for (const part of children(parts, 'docPart'))
				if (partKey(part) === glossaryEntryKey(entry)) parts.removeChild(part);
		parts.appendChild(docPartElement(doc, { ...entry, blocks: blocks[index]! }));
	}
	zip.file(partName, buildXml(doc));
	if (!file && !model.glossaryPart) {
		await ensureContentTypeOverride(zip, GLOSSARY_PART, GLOSSARY_CONTENT_TYPE);
		await ensureDocumentRelationship(zip, GLOSSARY_RELATIONSHIP, 'glossary/document.xml');
	}
}
