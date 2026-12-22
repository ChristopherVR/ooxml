/**
 * The notes master and handout master a deck gets when it has none.
 *
 * Frames, insets, text defaults and placeholder order are the ones PowerPoint writes in the files
 * it saves on its default 6858000 x 9144000 EMU (7.5 x 10 inch) page. A deck with another
 * `p:notesSz` gets the same layout in proportion.
 *
 * @module utils/auxiliary-master-defaults
 */
import { EMU_PER_PIXEL } from '../../../units/constants';
import type { PptxElement, PptxHandoutMaster, PptxNotesMaster, TextSegment } from '../types';
import type { XmlObject } from '../types';

export const DEFAULT_NOTES_MASTER_PATH = 'ppt/notesMasters/notesMaster1.xml';
export const DEFAULT_HANDOUT_MASTER_PATH = 'ppt/handoutMasters/handoutMaster1.xml';

const PAGE_WIDTH = 6858000;
const PAGE_HEIGHT = 9144000;
const TEXT_LEVELS = [
	'Click to edit Master text styles',
	'Second level',
	'Third level',
	'Fourth level',
	'Fifth level',
];
/** 12 pt in the model's CSS pixels, and in DrawingML's hundredths of a point. */
const FONT_SIZE_PX = 16;
const FONT_SIZE_XML = '1200';

type Role = 'hdr' | 'dt' | 'sldImg' | 'body' | 'ftr' | 'sldNum';

interface PlaceholderSpec {
	role: Role;
	name: string;
	frame: [x: number, y: number, cx: number, cy: number];
	align?: 'l' | 'r';
	anchor?: 'b' | 'ctr';
	field?: { type: string; guid: string };
	quarter?: boolean;
}

const HEADER: PlaceholderSpec = {
	role: 'hdr',
	name: 'Header Placeholder',
	frame: [0, 0, 2971800, 458788],
	align: 'l',
	quarter: true,
};
const DATE: PlaceholderSpec = {
	role: 'dt',
	name: 'Date Placeholder',
	frame: [3884613, 0, 2971800, 458788],
	align: 'r',
	field: { type: 'datetimeFigureOut', guid: '{0F9B84EA-7D68-4D60-9CB1-D50884785D1C}' },
};
const FOOTER: PlaceholderSpec = {
	role: 'ftr',
	name: 'Footer Placeholder',
	frame: [0, 8685213, 2971800, 458787],
	align: 'l',
	anchor: 'b',
	quarter: true,
};
const SLIDE_NUMBER: PlaceholderSpec = {
	role: 'sldNum',
	name: 'Slide Number Placeholder',
	frame: [3884613, 8685213, 2971800, 458787],
	align: 'r',
	anchor: 'b',
	field: { type: 'slidenum', guid: '{8D4E0FC9-F1F8-4FAE-9988-3BA365CFD46F}' },
	quarter: true,
};
const NOTES: readonly PlaceholderSpec[] = [
	HEADER,
	DATE,
	{
		role: 'sldImg',
		name: 'Slide Image Placeholder',
		frame: [685800, 1143000, 5486400, 3086100],
		anchor: 'ctr',
	},
	{
		role: 'body',
		name: 'Notes Placeholder',
		frame: [685800, 4400550, 5486400, 3600450],
		quarter: true,
	},
	FOOTER,
	SLIDE_NUMBER,
];
const HANDOUT: readonly PlaceholderSpec[] = [
	HEADER,
	{ ...DATE, quarter: true },
	FOOTER,
	SLIDE_NUMBER,
];

export interface AuxiliaryMasterPage {
	/** `p:notesSz`, in EMU. Handouts use the same page. */
	notesWidthEmu?: number | undefined;
	notesHeightEmu?: number | undefined;
	/** The date shown in the date field until it is next updated. */
	now?: Date | undefined;
}

type Frame = PlaceholderSpec['frame'];

function scaledFrame(frame: Frame, page: AuxiliaryMasterPage): Frame {
	const ratio = (size: number | undefined, base: number) =>
		size !== undefined && Number.isFinite(size) && size > 0 ? size / base : 1;
	const sx = ratio(page.notesWidthEmu, PAGE_WIDTH);
	const sy = ratio(page.notesHeightEmu, PAGE_HEIGHT);
	return [
		Math.round(frame[0] * sx),
		Math.round(frame[1] * sy),
		Math.round(frame[2] * sx),
		Math.round(frame[3] * sy),
	];
}

function fieldText(spec: PlaceholderSpec, now: Date): string {
	return spec.role === 'sldNum'
		? '‹#›'
		: `${now.getMonth() + 1}/${now.getDate()}/${now.getFullYear()}`;
}

function paragraphsXml(spec: PlaceholderSpec, now: Date): XmlObject | XmlObject[] {
	if (spec.role === 'body') {
		return TEXT_LEVELS.map((text, level) => ({
			'a:pPr': { '@_lvl': String(level) },
			'a:r': { 'a:rPr': { '@_lang': 'en-US' }, 'a:t': text },
		}));
	}
	return {
		...(spec.field && {
			'a:fld': {
				'@_id': spec.field.guid,
				'@_type': spec.field.type,
				'a:rPr': { '@_lang': 'en-US' },
				'a:t': fieldText(spec, now),
			},
		}),
		'a:endParaRPr': { '@_lang': 'en-US' },
	};
}

function shapeXml(spec: PlaceholderSpec, index: number, frame: Frame, now: Date): XmlObject {
	const isSlide = spec.role === 'sldImg';
	return {
		'p:nvSpPr': {
			'p:cNvPr': { '@_id': String(index + 2), '@_name': `${spec.name} ${index + 1}` },
			'p:cNvSpPr': {
				'a:spLocks': {
					'@_noGrp': '1',
					...(isSlide && { '@_noRot': '1', '@_noChangeAspect': '1' }),
				},
			},
			'p:nvPr': {
				'p:ph': {
					'@_type': spec.role,
					...(spec.quarter && { '@_sz': 'quarter' }),
					...(index > 0 && { '@_idx': String(index) }),
				},
			},
		},
		'p:spPr': {
			'a:xfrm': {
				'a:off': { '@_x': String(frame[0]), '@_y': String(frame[1]) },
				'a:ext': { '@_cx': String(frame[2]), '@_cy': String(frame[3]) },
			},
			'a:prstGeom': { '@_prst': 'rect', 'a:avLst': {} },
			...(isSlide && {
				'a:noFill': {},
				'a:ln': { '@_w': '12700', 'a:solidFill': { 'a:prstClr': { '@_val': 'black' } } },
			}),
		},
		'p:txBody': {
			'a:bodyPr': {
				'@_vert': 'horz',
				'@_lIns': '91440',
				'@_tIns': '45720',
				'@_rIns': '91440',
				'@_bIns': '45720',
				'@_rtlCol': '0',
				...(spec.anchor && { '@_anchor': spec.anchor }),
			},
			'a:lstStyle': spec.align
				? {
						'a:lvl1pPr': {
							'@_algn': spec.align,
							'a:defRPr': { '@_sz': FONT_SIZE_XML },
						},
					}
				: {},
			'a:p': paragraphsXml(spec, now),
		},
	};
}

function textSegments(spec: PlaceholderSpec, now: Date): TextSegment[] {
	const align = spec.align === 'r' ? 'right' : 'left';
	const style = { fontSize: FONT_SIZE_PX, align } as const;
	if (spec.role === 'body') {
		return TEXT_LEVELS.flatMap((text, level): TextSegment[] => {
			const run: TextSegment = {
				text,
				style: { ...style, paragraphMarginLeft: level * 48 },
				paragraphLevel: level,
			};
			return level === 0
				? [run]
				: [{ text: '\n', style: { ...style }, isParagraphBreak: true }, run];
		});
	}
	return [
		{
			text: spec.field ? fieldText(spec, now) : '',
			style: { ...style },
			...(spec.field && {
				fieldType: spec.field.type,
				fieldGuid: spec.field.guid,
				fieldGuidAttr: 'id' as const,
			}),
		},
	];
}

function placeholderElement(
	spec: PlaceholderSpec,
	index: number,
	page: AuxiliaryMasterPage,
	now: Date,
	idPrefix: string,
): PptxElement {
	const frame = scaledFrame(spec.frame, page);
	const segments = textSegments(spec, now);
	const text = segments.map((segment) => segment.text).join('');
	return {
		id: `${idPrefix}-shape-${index}`,
		type: text ? 'text' : 'shape',
		name: `${spec.name} ${index + 1}`,
		placeholderType: spec.role.toLowerCase(),
		x: Math.round(frame[0] / EMU_PER_PIXEL),
		y: Math.round(frame[1] / EMU_PER_PIXEL),
		width: Math.round(frame[2] / EMU_PER_PIXEL),
		height: Math.round(frame[3] / EMU_PER_PIXEL),
		xEmu: frame[0],
		yEmu: frame[1],
		widthEmu: frame[2],
		heightEmu: frame[3],
		text,
		textStyle: {
			fontSize: FONT_SIZE_PX,
			align: spec.align === 'r' ? 'right' : 'left',
			vAlign: spec.anchor === 'b' ? 'bottom' : spec.anchor === 'ctr' ? 'middle' : 'top',
			bodyInsetLeft: 9.6,
			bodyInsetTop: 4.8,
			bodyInsetRight: 9.6,
			bodyInsetBottom: 4.8,
		},
		textSegments: segments,
		shapeType: 'rect',
		shapeStyle:
			spec.role === 'sldImg' ? { strokeColor: '#000000', strokeWidth: 12700 / EMU_PER_PIXEL } : {},
		locks: {
			noGrouping: true,
			...(spec.role === 'sldImg' && { noRotation: true, noChangeAspect: true }),
		},
		rawXml: shapeXml(spec, index, frame, now),
	};
}

function masterModel(
	specs: readonly PlaceholderSpec[],
	path: string,
	idPrefix: string,
	page: AuxiliaryMasterPage,
) {
	const now = page.now ?? new Date();
	const elements = specs.map((spec, index) => placeholderElement(spec, index, page, now, idPrefix));
	return {
		path,
		placeholders: elements.map(({ x, y, width, height }, index) => ({
			type: specs[index]!.role,
			...(index > 0 && { idx: String(index) }),
			x,
			y,
			width,
			height,
		})),
		elements,
	};
}

/** The notes master PowerPoint starts from: header, date, slide, notes body, footer and number. */
export function createDefaultNotesMaster(page: AuxiliaryMasterPage = {}): PptxNotesMaster {
	return masterModel(NOTES, DEFAULT_NOTES_MASTER_PATH, 'notes-master', page);
}

/** The handout master PowerPoint starts from: header, date, footer and page number. */
export function createDefaultHandoutMaster(page: AuxiliaryMasterPage = {}): PptxHandoutMaster {
	return masterModel(HANDOUT, DEFAULT_HANDOUT_MASTER_PATH, 'handout-master', page);
}

/** The `p:sp` nodes of the default notes or handout master, for a part written from scratch. */
export function defaultAuxiliaryMasterShapes(
	kind: 'notes' | 'handout',
	page: AuxiliaryMasterPage = {},
): XmlObject[] {
	const now = page.now ?? new Date();
	return (kind === 'notes' ? NOTES : HANDOUT).map((spec, index) =>
		shapeXml(spec, index, scaledFrame(spec.frame, page), now),
	);
}

/** `p:notesStyle`: nine levels of 12 pt minor-font text, each stepped in half an inch. */
export function defaultNotesStyleXml(): XmlObject {
	const levels: XmlObject = {};
	for (let level = 0; level < 9; level++) {
		levels[`a:lvl${level + 1}pPr`] = {
			'@_marL': String(level * 457200),
			'@_algn': 'l',
			'@_defTabSz': '914400',
			'@_rtl': '0',
			'@_eaLnBrk': '1',
			'@_latinLnBrk': '0',
			'@_hangingPunct': '1',
			'a:defRPr': {
				'@_sz': FONT_SIZE_XML,
				'@_kern': FONT_SIZE_XML,
				'a:solidFill': { 'a:schemeClr': { '@_val': 'tx1' } },
				'a:latin': { '@_typeface': '+mn-lt' },
				'a:ea': { '@_typeface': '+mn-ea' },
				'a:cs': { '@_typeface': '+mn-cs' },
			},
		};
	}
	return levels;
}
