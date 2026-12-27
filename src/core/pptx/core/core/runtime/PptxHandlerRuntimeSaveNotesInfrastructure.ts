import type { PptxNotesMaster, PptxSlide, XmlObject } from '../../types';
import {
	defaultAuxiliaryMasterShapes,
	defaultNotesStyleXml,
	type AuxiliaryMasterPage,
} from '../../utils/auxiliary-master-defaults';
import { notesObjects } from '../../utils/shared-model';
import type { PptxSaveConstants } from '../factories';
import { notesShapesChanged } from '../builders/notes-page-shapes';
import { saveEnvironmentOf } from '../../../../opc/reproducible';
import { parseRelationships, resolvePartPath } from '../../../../opc/relationships';
import { PptxHandlerRuntime as PptxHandlerRuntimeBase } from './PptxHandlerRuntimeSaveViewProperties';

const NOTES_MASTER_CONTENT_TYPE =
	'application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml';

function asArray(value: unknown): XmlObject[] {
	return Array.isArray(value) ? (value as XmlObject[]) : value ? [value as XmlObject] : [];
}

function relationshipBase(strict: boolean): string {
	return strict
		? 'http://purl.oclc.org/ooxml/officeDocument/relationships/'
		: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
}

function presentationNamespace(strict: boolean): string {
	return strict
		? 'http://purl.oclc.org/ooxml/presentationml/main'
		: 'http://schemas.openxmlformats.org/presentationml/2006/main';
}

function drawingNamespace(strict: boolean): string {
	return strict
		? 'http://purl.oclc.org/ooxml/drawingml/main'
		: 'http://schemas.openxmlformats.org/drawingml/2006/main';
}

export class PptxHandlerRuntime extends PptxHandlerRuntimeBase {
	/** Ensure authored notes, or an authored notes master, have the notes-master OPC infrastructure. */
	protected async ensureNotesMasterInfrastructure(
		slides: readonly PptxSlide[],
		notesMaster: PptxNotesMaster | undefined,
		constants: PptxSaveConstants,
	): Promise<void> {
		const needsNotes =
			notesMaster !== undefined ||
			slides.some(
				(slide) =>
					Boolean(slide.notes) ||
					Boolean(slide.notesSegments?.some((segment) => segment.text)) ||
					notesShapesChanged(slide.notesShapes, undefined) ||
					notesObjects.has(slide),
			);
		if (
			!needsNotes ||
			Object.keys(this.zip.files).some((path) =>
				/^ppt\/notesMasters\/notesMaster\d+\.xml$/u.test(path),
			)
		) {
			return;
		}
		const relsPath = 'ppt/_rels/presentation.xml.rels';
		const relsXml = await this.zip.file(relsPath)?.async('string');
		if (!relsXml || !this.presentationData) return;
		if (
			Array.from(parseRelationships(relsXml).values()).some(
				(relationship) =>
					relationship.type.endsWith('/notesMaster') &&
					relationship.mode !== 'External' &&
					this.zip.file(resolvePartPath('ppt/presentation.xml', relationship.target)),
			)
		)
			return;

		const strict = constants.conformance === 'strict';
		const masterPath = 'ppt/notesMasters/notesMaster1.xml';
		const themePath = await this.copyThemeForAuxiliaryMaster();
		this.zip.file(masterPath, this.builder.build(this.buildDefaultNotesMaster(strict)));
		this.zip.file(
			'ppt/notesMasters/_rels/notesMaster1.xml.rels',
			this.builder.build({
				Relationships: {
					'@_xmlns': constants.relationshipsNamespace,
					Relationship: {
						'@_Id': 'rId1',
						'@_Type': `${relationshipBase(strict)}theme`,
						'@_Target': `../theme/${themePath.slice(themePath.lastIndexOf('/') + 1)}`,
					},
				},
			}),
		);

		const relsData = this.parser.parse(relsXml) as XmlObject;
		const relsRoot = (relsData['Relationships'] ?? {}) as XmlObject;
		const relationships = asArray(relsRoot['Relationship']);
		const usedIds = new Set(relationships.map((rel) => String(rel['@_Id'] ?? '')));
		let index = 1;
		while (usedIds.has(`rId${index}`)) {
			index += 1;
		}
		const relationshipId = `rId${index}`;
		relationships.push({
			'@_Id': relationshipId,
			'@_Type': `${relationshipBase(strict)}notesMaster`,
			'@_Target': 'notesMasters/notesMaster1.xml',
		});
		relsRoot['Relationship'] = relationships;
		relsData['Relationships'] = relsRoot;
		this.zip.file(relsPath, this.builder.build(relsData));

		const presentation = this.presentationData['p:presentation'] as XmlObject;
		const notesMasterIdList: XmlObject = {
			'p:notesMasterId': { '@_r:id': relationshipId },
		};
		const reordered: XmlObject = {};
		let inserted = false;
		for (const [key, value] of Object.entries(presentation)) {
			if (!inserted && (key === 'p:handoutMasterIdLst' || key === 'p:sldIdLst')) {
				reordered['p:notesMasterIdLst'] = notesMasterIdList;
				inserted = true;
			}
			reordered[key] = value;
		}
		if (!inserted) {
			reordered['p:notesMasterIdLst'] = notesMasterIdList;
		}
		for (const key of Object.keys(presentation)) {
			delete presentation[key];
		}
		Object.assign(presentation, reordered);
		await this.addContentTypeOverride(`/${masterPath}`, NOTES_MASTER_CONTENT_TYPE);
	}

	/**
	 * Copy the deck's theme for a notes or handout master and return the new part's path.
	 * PowerPoint requires each of these masters to own an independent theme part.
	 */
	protected async copyThemeForAuxiliaryMaster(): Promise<string> {
		const sourceThemePath =
			Object.keys(this.zip.files).find((path) => /^ppt\/theme\/theme\d+\.xml$/u.test(path)) ??
			'ppt/theme/theme1.xml';
		let themeIndex = 1;
		while (this.zip.file(`ppt/theme/theme${themeIndex}.xml`)) themeIndex += 1;
		const themePath = `ppt/theme/theme${themeIndex}.xml`;
		const themeBytes = await this.zip.file(sourceThemePath)?.async('uint8array');
		const theme = themeBytes ?? this.buildThemeXml(themePath, undefined);
		if (!theme) throw new Error('Cannot create a master theme from the presentation state');
		this.zip.file(themePath, theme);
		const themeRelationships = await this.zip
			.file(`ppt/theme/_rels/${sourceThemePath.slice(sourceThemePath.lastIndexOf('/') + 1)}.rels`)
			?.async('uint8array');
		if (themeRelationships)
			this.zip.file(`ppt/theme/_rels/theme${themeIndex}.xml.rels`, themeRelationships);
		await this.addContentTypeOverride(
			`/${themePath}`,
			'application/vnd.openxmlformats-officedocument.theme+xml',
		);
		return themePath;
	}

	/** The page a notes or handout master written from scratch is laid out on. */
	protected auxiliaryMasterPage(): AuxiliaryMasterPage {
		const presentation = this.presentationData?.['p:presentation'] as XmlObject | undefined;
		const size = presentation?.['p:notesSz'] as XmlObject | undefined;
		return {
			notesWidthEmu: Number(size?.['@_cx']),
			notesHeightEmu: Number(size?.['@_cy']),
			now: saveEnvironmentOf(this.zip).now,
		};
	}

	private buildDefaultNotesMaster(strict: boolean): XmlObject {
		return {
			'p:notesMaster': {
				'@_xmlns:a': drawingNamespace(strict),
				'@_xmlns:r': `${relationshipBase(strict).slice(0, -1)}`,
				'@_xmlns:p': presentationNamespace(strict),
				'p:cSld': {
					'p:bg': { 'p:bgRef': { '@_idx': '1001', 'a:schemeClr': { '@_val': 'bg1' } } },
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
						'p:sp': defaultAuxiliaryMasterShapes('notes', this.auxiliaryMasterPage()),
					},
				},
				'p:clrMap': {
					'@_accent1': 'accent1',
					'@_accent2': 'accent2',
					'@_accent3': 'accent3',
					'@_accent4': 'accent4',
					'@_accent5': 'accent5',
					'@_accent6': 'accent6',
					'@_bg1': 'lt1',
					'@_bg2': 'lt2',
					'@_folHlink': 'folHlink',
					'@_hlink': 'hlink',
					'@_tx1': 'dk1',
					'@_tx2': 'dk2',
				},
				'p:notesStyle': defaultNotesStyleXml(),
			},
		};
	}

	protected async addContentTypeOverride(partName: string, contentType: string): Promise<void> {
		const xml = await this.zip.file('[Content_Types].xml')?.async('string');
		if (!xml) {
			return;
		}
		const data = this.parser.parse(xml) as XmlObject;
		const root = (data['Types'] ?? {}) as XmlObject;
		const overrides = asArray(root['Override']);
		if (!overrides.some((entry) => entry['@_PartName'] === partName)) {
			overrides.push({ '@_PartName': partName, '@_ContentType': contentType });
		}
		root['Override'] = overrides;
		data['Types'] = root;
		this.zip.file('[Content_Types].xml', this.builder.build(data));
	}
}
