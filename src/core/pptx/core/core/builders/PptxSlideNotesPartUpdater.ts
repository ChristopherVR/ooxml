import type { XMLBuilder, XMLParser } from 'fast-xml-parser';
import type JSZip from 'jszip';

import type { CompatibilityWarningInput } from '../../services';
import type { PptxSlide, XmlObject } from '../../types';
import {
	type AlternateContentBlock,
	reapplyAlternateContentToTree,
	selectAlternateContentBranch,
	unwrapAlternateContent,
} from '../../utils/alternate-content';
import { partRelsPath } from '../../utils/part-rels-path';
import { notesObjects } from '../../utils/shared-model';
import { canonicalJson } from '../runtime/table-style-xml-helpers';
import {
	addsNotesBody,
	notesShapesChanged,
	recoverNotesShapes,
	rewrittenNotesShapes,
	writeNotesPageShapes,
} from './notes-page-shapes';
import type { KnownNotesShapes } from './notes-page-shapes';
import { PptxShapeIdValidator } from './PptxShapeIdValidator';
import { PptxSlideRelationshipRegistry } from './PptxSlideRelationshipRegistry';
import { startsWithMarkup } from '../runtime/load-part-reader';
import { withAuthoredParagraphOrder } from '../runtime/paragraph-sibling-order';
import { refusedPartWarning } from '../runtime/refused-parts';
import type { IPptxSlideRelationshipRegistry } from './PptxSlideRelationshipRegistry';

/** The speaker notes of a slide as text to compare: what the notes part is written from. */
export function notesContentKey({
	notes,
	notesSegments,
}: Pick<PptxSlide, 'notes' | 'notesSegments'>): string {
	return canonicalJson([notes ?? '', notesSegments ?? []]);
}

/** A notes part as it was last read or written, and what it says ({@link notesContentKey}). */
export interface ReadNotesPart {
	xml: string;
	content: string;
	/** The objects of its page. */
	shapes?: KnownNotesShapes | undefined;
}

/**
 * Keep the entry of a part that a later step of the same save wrote again from `before` to `after`
 * (Strict markup, a repaired id). `ids` are the object ids that changed with it.
 */
export function noteRewrittenNotesPart(
	parts: Map<string, ReadNotesPart>,
	path: string,
	before: string,
	after: string,
	ids: ReadonlyMap<string, string> = new Map(),
): void {
	const read = parts.get(path);
	if (read?.xml !== before) return;
	parts.set(path, { ...read, xml: after, shapes: rewrittenNotesShapes(read.shapes, ids) });
}

const hasText = ({ notes, notesSegments }: PptxSlide): boolean =>
	notes !== undefined || Boolean(notesSegments?.length);

function shapeTree(notes: XmlObject): XmlObject | undefined {
	const root = notes['p:notes'] as XmlObject | undefined;
	return (root?.['p:cSld'] as XmlObject | undefined)?.['p:spTree'] as XmlObject | undefined;
}

/** The envelope that a shape of a notes page was in. */
const envelopes = new WeakMap<XmlObject, AlternateContentBlock>();

/**
 * Take the text shapes of `tree` out of their `mc:AlternateContent`: PowerPoint puts the notes in
 * one when they have an equation.
 */
function unwrapShapes(tree: XmlObject): void {
	const all = [tree['mc:AlternateContent'] ?? []].flat() as XmlObject[];
	const isText = (envelope: XmlObject): boolean => {
		const branch = selectAlternateContentBranch(envelope);
		return [branch?.['p:sp'] ?? []].flat().length === 1 && !branch?.['mc:AlternateContent'];
	};
	const shapes = all.filter(isText);
	if (shapes.length === 0) return;
	const others = all.filter((envelope) => !shapes.includes(envelope));
	tree['mc:AlternateContent'] = shapes;
	for (const block of unwrapAlternateContent(tree))
		for (const { node } of block.childRefs) envelopes.set(node, block);
	if (others.length > 0) tree['mc:AlternateContent'] = others;
}

/** `notes` with its shapes in the envelopes they were read from. */
function withEnvelopes(notes: XmlObject): XmlObject {
	const tree = shapeTree(notes);
	if (!tree) return notes;
	const root = notes['p:notes'] as XmlObject;
	const slide = { ...(root['p:cSld'] as XmlObject) };
	slide['p:spTree'] = reapplyAlternateContentToTree(tree, envelopes);
	return { ...notes, 'p:notes': { ...root, 'p:cSld': slide } };
}

/**
 * A notes part whose objects each have an id of their own, for an edit to find the object it means.
 * The loader and the save read it alike, so both give the same new ids to what shares one.
 */
export function parseNotesPart(parser: Pick<XMLParser, 'parse'>, xml: string): XmlObject {
	const part = parser.parse(xml) as XmlObject;
	const tree = shapeTree(part);
	if (tree) {
		const list = (value: unknown) => (value === undefined ? [] : [value].flat());
		new PptxShapeIdValidator().repairShapeIds(tree, list, part, 0, 'first');
		unwrapShapes(tree);
	}
	return part;
}

export interface PptxSlideNotesPartUpdaterInput {
	slide: PptxSlide;
	relationshipRegistry: IPptxSlideRelationshipRegistry;
	slideNotesRelationshipType: string;
	zip: JSZip;
	parser: XMLParser;
	xmlBuilder: XMLBuilder;
	/** By part path. */
	readNotesParts: Map<string, ReadNotesPart>;
	resolvePartPath: (slidePath: string, relationshipTarget: string) => string;
	updateNotesXmlText: (
		notesXmlObject: XmlObject,
		notesText: string,
		notesSegments?: PptxSlide['notesSegments'],
		resolveHyperlinkRelationshipId?: (target: string) => string | undefined,
	) => boolean;
	compatibilityReporter: {
		reportWarning: (warning: CompatibilityWarningInput) => void;
	};
}

export interface IPptxSlideNotesPartUpdater {
	updateNotesPart(init: PptxSlideNotesPartUpdaterInput): Promise<void>;
}

export class PptxSlideNotesPartUpdater implements IPptxSlideNotesPartUpdater {
	public async updateNotesPart(init: PptxSlideNotesPartUpdaterInput): Promise<void> {
		const { slide } = init;
		const notesRelationship = init.relationshipRegistry.findFirstByTypeOrTargetIncludes(
			init.slideNotesRelationshipType,
			'notesslide',
		);
		if (!notesRelationship) {
			if (
				!hasText(slide) &&
				!notesShapesChanged(slide.notesShapes, undefined) &&
				!notesObjects.has(slide)
			) {
				return;
			}
			await this.createNotesPart(init);
			return;
		}

		const notesTarget = String(notesRelationship['@_Target'] || '').trim();
		if (notesTarget.length === 0) {
			return;
		}

		const notesPath = init.resolvePartPath(init.slide.id, notesTarget);
		const notesXml = await init.zip.file(notesPath)?.async('string');
		if (!notesXml) {
			this.reportMissingNotesPart(init, notesPath);
			return;
		}

		// Notes nobody edited stay as they are: rewriting them drops what the editor does not
		// model (an equation, for one) because something else on the slide changed.
		const content = notesContentKey(init.slide);
		const read = init.readNotesParts.get(notesPath);
		const markup = startsWithMarkup(notesXml);
		let parsed: XmlObject | undefined;
		const notesPart = () => (parsed ??= markup ? parseNotesPart(init.parser, notesXml) : {});
		const { known: shapes, complete } =
			read?.xml === notesXml && read.shapes
				? { known: read.shapes, complete: true }
				: this.recoveredShapes(slide, notesPart());
		const shapesChanged = notesShapesChanged(slide.notesShapes, shapes);
		if (!complete) {
			this.reportIncompleteObjects(init, notesPath);
		}
		// A slide without notes says so only of a part this session knows: undoing the first notes
		// empties it, and what was never read stays.
		const isKnown = read?.xml === notesXml;
		const textChanged =
			(isKnown && read.content !== content) ||
			(hasText(slide) && (!isKnown || addsNotesBody(slide.notesShapes, shapes)));
		const objects = markup ? notesObjects.get(slide) : undefined;
		const foreign = objects?.(shapes, shapeTree(notesPart()));
		if (!textChanged && !shapesChanged && !foreign) {
			return;
		}

		if (!markup) {
			// The part was not read, so new notes get a part of their own and no notes change nothing.
			const written = init.slide.notes || init.slide.notesSegments?.some(({ text }) => text);
			if (written && (await this.createNotesPart(init, String(notesRelationship['@_Type'])))) {
				init.compatibilityReporter.reportWarning(
					refusedPartWarning(notesPath, 'save', init.slide.id),
				);
			}
			return;
		}

		const relsPath = partRelsPath(notesPath);
		const relsXml = await init.zip.file(relsPath)?.async('string');
		const relsRoot = relsXml
			? (init.parser.parse(relsXml)?.['Relationships'] as XmlObject | undefined)
			: undefined;
		const authored = relsRoot?.['Relationship'] as XmlObject | XmlObject[] | undefined;
		const relationships = authored ? [authored].flat() : [];
		const known = relationships.length;
		const notesXmlObject = notesPart();
		const tree = shapeTree(notesXmlObject);
		const brought = await foreign?.(init.zip, relationships, this.reporter(init));
		const placed =
			(shapesChanged || brought) && tree
				? writeNotesPageShapes(tree, slide.notesShapes, shapes, brought)
				: shapes;
		if (
			textChanged &&
			!init.updateNotesXmlText(
				notesXmlObject,
				slide.notes ?? '',
				slide.notesSegments,
				this.linkResolver(init, relationships),
			)
		) {
			this.reportSkippedNotesUpdate(init);
			if (!shapesChanged && !brought) {
				return;
			}
		}

		const written = String(
			init.xmlBuilder.build(withAuthoredParagraphOrder(withEnvelopes(notesXmlObject))),
		);
		init.zip.file(notesPath, written);
		init.readNotesParts.set(notesPath, { xml: written, content, shapes: placed });
		if (relationships.length > known) {
			init.zip.file(relsPath, this.buildRelationships(init, relationships));
		}
	}

	private reporter(init: PptxSlideNotesPartUpdaterInput) {
		return (warning: CompatibilityWarningInput) =>
			init.compatibilityReporter.reportWarning(warning);
	}

	/** The objects of a part that is not as this session last read or wrote it. */
	private recoveredShapes(
		slide: PptxSlide,
		notesPart: XmlObject,
	): { known: KnownNotesShapes | undefined; complete: boolean } {
		const tree = shapeTree(notesPart);
		return slide.notesShapes && tree
			? recoverNotesShapes(tree, slide.notesShapes)
			: { known: undefined, complete: true };
	}

	/** Find or add the relationship of a link in the notes, in the notes part's own list. */
	private linkResolver(init: PptxSlideNotesPartUpdaterInput, relationships: XmlObject[]) {
		const registry = new PptxSlideRelationshipRegistry({
			relationships,
			hyperlinkRelationshipType: init.slideNotesRelationshipType.replace(
				/notesSlide$/u,
				'hyperlink',
			),
		});
		return (target: string) => registry.resolveHyperlinkRelationshipId(target);
	}

	private buildRelationships(
		init: PptxSlideNotesPartUpdaterInput,
		relationships: XmlObject[],
	): string {
		return init.xmlBuilder.build({
			Relationships: {
				'@_xmlns': 'http://schemas.openxmlformats.org/package/2006/relationships',
				Relationship: relationships,
			},
		});
	}

	/** Writes the notes to a new part, in place of the slide's relationships of type `replaced`. */
	private async createNotesPart(
		init: PptxSlideNotesPartUpdaterInput,
		replaced?: string,
	): Promise<boolean> {
		const notesMasterPath = Object.keys(init.zip.files).find((path) =>
			/^ppt\/notesMasters\/notesMaster\d+\.xml$/u.test(path),
		);
		if (!notesMasterPath) {
			this.reportMissingNotesRelationship(init);
			return false;
		}
		if (replaced) init.relationshipRegistry.removeRelationshipsByType(replaced);
		const notesPath = this.nextNotesPartPath(init.zip);
		const fileName = notesPath.slice(notesPath.lastIndexOf('/') + 1);
		const strict = init.slideNotesRelationshipType.startsWith('http://purl.oclc.org/');
		const relationshipBase = strict
			? 'http://purl.oclc.org/ooxml/officeDocument/relationships/'
			: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
		const relationshipId = init.relationshipRegistry.nextRelationshipId();
		init.relationshipRegistry.upsertRelationship(
			relationshipId,
			init.slideNotesRelationshipType,
			`../notesSlides/${fileName}`,
		);
		const notesXmlObject = this.buildNotesSlide(init.slide, strict);
		const relationships: XmlObject[] = [
			{
				'@_Id': 'rId1',
				'@_Type': `${relationshipBase}notesMaster`,
				'@_Target': `../notesMasters/${notesMasterPath.slice(notesMasterPath.lastIndexOf('/') + 1)}`,
			},
			{
				'@_Id': 'rId2',
				'@_Type': `${relationshipBase}slide`,
				'@_Target': `../slides/${init.slide.id.slice(init.slide.id.lastIndexOf('/') + 1)}`,
			},
		];
		const tree = shapeTree(notesXmlObject);
		const shapes =
			init.slide.notesShapes && tree
				? writeNotesPageShapes(
						tree,
						init.slide.notesShapes,
						undefined,
						await notesObjects.get(init.slide)?.()?.(init.zip, relationships, this.reporter(init)),
					)
				: new Map();
		init.updateNotesXmlText(
			notesXmlObject,
			init.slide.notes ?? init.slide.notesSegments?.map((segment) => segment.text).join('') ?? '',
			init.slide.notesSegments,
			this.linkResolver(init, relationships),
		);
		const written = String(init.xmlBuilder.build(notesXmlObject));
		init.zip.file(notesPath, written);
		init.readNotesParts.set(notesPath, {
			xml: written,
			content: notesContentKey(init.slide),
			shapes,
		});
		init.zip.file(
			`ppt/notesSlides/_rels/${fileName}.rels`,
			this.buildRelationships(init, relationships),
		);
		await this.addNotesContentType(init, notesPath);
		return true;
	}

	private nextNotesPartPath(zip: JSZip): string {
		const used = new Set<number>();
		for (const path of Object.keys(zip.files)) {
			const index = /^ppt\/notesSlides\/notesSlide(?<index>\d+)\.xml$/u.exec(path)?.groups?.index;
			if (index) {
				used.add(Number.parseInt(index, 10));
			}
		}
		let index = 1;
		while (used.has(index)) {
			index += 1;
		}
		return `ppt/notesSlides/notesSlide${index}.xml`;
	}

	private buildNotesSlide(slide: PptxSlide, strict: boolean): XmlObject {
		const notesText =
			slide.notes ??
			slide.notesSegments?.map((segment) => String(segment.text ?? '')).join('') ??
			'';
		const p = strict
			? 'http://purl.oclc.org/ooxml/presentationml/main'
			: 'http://schemas.openxmlformats.org/presentationml/2006/main';
		const a = strict
			? 'http://purl.oclc.org/ooxml/drawingml/main'
			: 'http://schemas.openxmlformats.org/drawingml/2006/main';
		const r = strict
			? 'http://purl.oclc.org/ooxml/officeDocument/relationships'
			: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
		return {
			'p:notes': {
				'@_xmlns:a': a,
				'@_xmlns:r': r,
				'@_xmlns:p': p,
				'p:cSld': {
					'p:spTree': {
						'p:nvGrpSpPr': {
							'p:cNvPr': { '@_id': '1', '@_name': '' },
							'p:cNvGrpSpPr': {},
							'p:nvPr': {},
						},
						'p:grpSpPr': {
							'a:xfrm': {
								'a:off': { '@_x': '0', '@_y': '0' },
								'a:ext': { '@_cx': '0', '@_cy': '0' },
								'a:chOff': { '@_x': '0', '@_y': '0' },
								'a:chExt': { '@_cx': '0', '@_cy': '0' },
							},
						},
						// The slide picture first, as PowerPoint writes it: without it the page has no slide.
						'p:sp': [
							{
								'p:nvSpPr': {
									'p:cNvPr': { '@_id': '2', '@_name': 'Slide Image Placeholder 1' },
									'p:cNvSpPr': {
										'a:spLocks': { '@_noGrp': '1', '@_noRot': '1', '@_noChangeAspect': '1' },
									},
									'p:nvPr': { 'p:ph': { '@_type': 'sldImg' } },
								},
								'p:spPr': {},
							},
							{
								'p:nvSpPr': {
									'p:cNvPr': { '@_id': '3', '@_name': 'Notes Placeholder 2' },
									'p:cNvSpPr': {},
									'p:nvPr': { 'p:ph': { '@_type': 'body', '@_idx': '1' } },
								},
								'p:spPr': {},
								'p:txBody': {
									'a:bodyPr': {},
									'a:lstStyle': {},
									'a:p': {
										'a:r': { 'a:rPr': { '@_lang': 'en-US' }, 'a:t': notesText },
										'a:endParaRPr': { '@_lang': 'en-US' },
									},
								},
							},
						],
					},
				},
				'p:clrMapOvr': { 'a:masterClrMapping': {} },
			},
		};
	}

	private async addNotesContentType(
		init: PptxSlideNotesPartUpdaterInput,
		notesPath: string,
	): Promise<void> {
		const xml = await init.zip.file('[Content_Types].xml')?.async('string');
		if (!xml) {
			return;
		}
		const data = init.parser.parse(xml) as XmlObject;
		const root = (data['Types'] ?? {}) as XmlObject;
		const raw = root['Override'];
		const overrides = Array.isArray(raw) ? (raw as XmlObject[]) : raw ? [raw as XmlObject] : [];
		overrides.push({
			'@_PartName': `/${notesPath}`,
			'@_ContentType':
				'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml',
		});
		root['Override'] = overrides;
		data['Types'] = root;
		init.zip.file('[Content_Types].xml', init.xmlBuilder.build(data));
	}

	private reportMissingNotesRelationship(init: PptxSlideNotesPartUpdaterInput): void {
		init.compatibilityReporter.reportWarning({
			code: 'SAVE_NOTES_RELATIONSHIP_MISSING',
			message:
				'Slide notes were edited, but the slide has no notes relationship. Notes update was skipped.',
			scope: 'save',
			slideId: init.slide.id,
		});
	}

	private reportMissingNotesPart(init: PptxSlideNotesPartUpdaterInput, notesPath: string): void {
		init.compatibilityReporter.reportWarning({
			code: 'SAVE_NOTES_PART_MISSING',
			message:
				'Speaker notes relationship exists but the notes part is missing. Notes update was skipped.',
			scope: 'save',
			slideId: init.slide.id,
			xmlPath: notesPath,
		});
	}

	private reportIncompleteObjects(init: PptxSlideNotesPartUpdaterInput, notesPath: string): void {
		init.compatibilityReporter.reportWarning({
			code: 'SAVE_NOTES_OBJECTS_INCOMPLETE',
			message:
				'The notes page was not as this session last read it. Objects that were removed from it may still be in the file.',
			scope: 'save',
			slideId: init.slide.id,
			xmlPath: notesPath,
		});
	}

	private reportSkippedNotesUpdate(init: PptxSlideNotesPartUpdaterInput): void {
		init.compatibilityReporter.reportWarning({
			code: 'SAVE_NOTES_UPDATE_SKIPPED',
			message:
				'Speaker notes were present but no editable notes body was found. Notes were left unchanged.',
			scope: 'save',
			slideId: init.slide.id,
		});
	}
}
