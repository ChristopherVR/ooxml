// Run properties as they come back from HTML attributes (`data-run-props`, `data-run-properties`).
// The editor writes them when text is copied, but a pasted page can put any JSON there, and the
// values reach CSS, layout and the saved file. Each field is rebuilt here from what it may hold:
// an enumeration, a hex colour, a bounded number, bounded text. Anything else is left out.
import {
	isStBorder,
	isStBrClear,
	isStCombineBrackets,
	isStEm,
	isStFFTextType,
	isStHighlightColor,
	isStInfoTextType,
	isStPTabAlignment,
	isStPTabLeader,
	isStPTabRelativeTo,
	isStTheme,
	isStThemeColor,
} from '../generated/wml-simple-types';
import type { TextRun } from '../model';
import { isWordUnderlineStyle } from '../underline';
import { controlFromValue } from './content-control-spans';
import {
	each,
	flag,
	integer,
	list,
	matching,
	object,
	on,
	oneOf,
	text,
	when,
	within,
	xml,
	type Reader,
} from '../data-readers';
import { TEXT_EFFECT_FIELDS } from '../text-effect-data';

const MAX_DATA = 4 * 1024 * 1024;
/** Items of a list: the data as a whole is bounded, so no list of a file is too long. */
const MAX_ITEMS = 1_000_000;
/** What stands around a run is written and read again one inside the other. */
const MAX_NESTED = 1000;

const color = matching(/^(?:auto|#?[0-9a-f]{6})$/i);
// Texts are as long as a file has them: one that is left out is lost for whoever shares the file.
const name = text(MAX_DATA);
const session = matching(/^[0-9a-f]{1,8}$/i);
const points = within(0, 32_767);
const twips = within(-1_000_000, 1_000_000);
const fraction = within(0, 1);

const themeColor = object({ token: when(isStThemeColor), tint: fraction, shade: fraction }, [
	'token',
]);
const themeFont = when((value) => value === 'major' || value === 'minor' || isStTheme(value));
const revision = object(
	{
		kind: oneOf('insert', 'delete', 'moveFrom', 'moveTo', 'formatChange'),
		author: name,
		date: text(64),
		dateUtc: text(64),
		id: name,
		move: object({ name, rangeId: name }, ['name']),
		previousRunPropertiesXml: xml('rPr'),
	},
	['kind', 'author', 'id'],
);
const symbolFields = { font: name, char: matching(/^[0-9a-f]{1,8}$/i) };
const info = object({ type: when(isStInfoTextType), value: name }, ['type', 'value']);
const control: Reader = (value) => controlFromValue(value, 'inline');
const token = matching(/^[A-Za-z0-9]{1,64}$/);

export const SCENE_NUMBERS = [
	...['cameraFieldOfView', 'cameraZoom', 'cameraRotX', 'cameraRotY', 'cameraRotZ'],
	...['lightRigRotX', 'lightRigRotY', 'lightRigRotZ'],
	...['backdropAnchorX', 'backdropAnchorY', 'backdropAnchorZ'],
	...['backdropNormalX', 'backdropNormalY', 'backdropNormalZ'],
	...['backdropUpX', 'backdropUpY', 'backdropUpZ'],
];
export const SHAPE_NUMBERS = [
	...['extrusionHeight', 'z', 'contourWidth', 'bevelTopWidth', 'bevelTopHeight'],
	...['bevelBottomWidth', 'bevelBottomHeight'],
];
const coordinate = within(-(2 ** 53), 2 ** 53);

/** Every run property a copied run or inline object carries, with what it may hold. */
export const RUN_FIELDS: { readonly [K in keyof TextRun]?: Reader } = {
	...each(
		[
			...['bold', 'italic', 'underline', 'strike', 'rtl', 'forceComplexScript'],
			...['boldComplexScript', 'italicComplexScript', 'caps', 'smallCaps', 'doubleStrike'],
			...['outline', 'shadow', 'emboss', 'imprint', 'vanish', 'noProof', 'snapToGrid'],
		],
		flag,
	),
	...each(
		[
			...['language', 'eastAsiaLanguage', 'bidiLanguage'],
			'fontFamily',
			'fontFamilyHAnsi',
			'fontFamilyEastAsia',
			'fontFamilyComplexScript',
			'style',
		],
		name,
	),
	...each(['color', 'underlineColor', 'shadingFill'], color),
	...each(['colorTheme', 'underlineColorTheme', 'shadingThemeFill'], themeColor),
	...each(['fontSize', 'fontSizeComplexScript'], points),
	...each(['sourceRunPropertiesXml', 'restoredRunPropertiesXml'], xml('rPr')),
	...each(['revisionSessionId', 'formattingSessionId'], session),
	...each(['revision', 'formatRevision', 'insertion'], revision),
	highlight: when(isStHighlightColor),
	verticalAlign: oneOf('baseline', 'superscript', 'subscript'),
	fontHAnsiInherited: on,
	fontHint: oneOf('eastAsia'),
	fontTheme: object(each(['ascii', 'hAnsi', 'eastAsia', 'cs'], themeFont)),
	underlineStyle: when((value) => typeof value === 'string' && isWordUnderlineStyle(value)),
	characterSpacingTwips: twips,
	textScalePercent: within(0, 600),
	fitText: object({ widthTwips: twips, id: integer }, ['widthTwips']),
	emphasis: when(isStEm),
	eastAsianLayout: object({
		id: integer,
		combineBrackets: when(isStCombineBrackets),
		...each(['combine', 'vert', 'vertCompress'], flag),
	}),
	...TEXT_EFFECT_FIELDS,
	textScene3d: object(
		{
			scene: object({
				...each(SCENE_NUMBERS, coordinate),
				...each(['cameraPreset', 'lightRigType', 'lightRigDirection'], token),
				hasBackdrop: flag,
			}),
			shape: object({
				...each(SHAPE_NUMBERS, coordinate),
				...each(['presetMaterial', 'bevelTopType', 'bevelBottomType'], token),
			}),
		},
		['scene'],
	),
	kerningHalfPoints: points,
	positionHalfPoints: within(-32_767, 32_767),
	textBorder: object({
		style: when(isStBorder),
		sizeEighthPoints: points,
		color,
		themeColor: when(isStThemeColor),
		themeTint: fraction,
		themeShade: fraction,
		spacePoints: points,
		shadow: flag,
	}),
	symbol: object(symbolFields, ['font', 'char']),
	symbols: list(
		MAX_ITEMS,
		object({ offset: integer, length: integer, ...symbolFields }, [
			...['offset', 'length', 'font', 'char'],
		]),
	),
	positionalTab: object(
		{
			alignment: when(isStPTabAlignment),
			relativeTo: when(isStPTabRelativeTo),
			leader: when(isStPTabLeader),
		},
		['alignment', 'relativeTo'],
	),
	literalSoftHyphens: (value) => (value === true ? true : list(MAX_ITEMS, integer)(value)),
	breakClear: when(isStBrClear),
	noteMark: oneOf('footnote', 'endnote'),
	noteSeparator: oneOf('separator', 'continuationSeparator'),
	field: object({ instr: name, simple: flag }, ['instr']),
	fieldInstanceId: name,
	fieldFlags: object(each(['locked', 'dirty'], flag)),
	formField: object(
		{
			kind: oneOf('text', 'checkbox', 'dropDown'),
			name,
			...each(['enabled', 'calcOnExit'], flag),
			...each(['entryMacro', 'exitMacro'], name),
			...each(['helpText', 'statusText'], info),
			textInput: object({
				type: when(isStFFTextType),
				default: name,
				maxLength: integer,
				format: name,
			}),
			checkBox: object({
				...each(['default', 'checked', 'sizeAuto'], flag),
				size: points,
			}),
			dropDown: object({ entries: list(MAX_ITEMS, name), result: integer, default: integer }, [
				'entries',
			]),
			sourceXml: xml('ffData'),
		},
		['kind'],
	),
	commentIds: list(MAX_ITEMS, name),
	contentControl: control,
	outerContentControls: list(MAX_NESTED, control),
	link: object(each(['href', 'anchor', 'tooltip', 'relationshipId'], name)),
	bidiControls: list(
		MAX_NESTED,
		object({ kind: oneOf('dir', 'bdo'), direction: oneOf('ltr', 'rtl') }, ['kind', 'direction']),
	),
};
const readRun = object(RUN_FIELDS as Record<string, Reader>);

/** The run properties in `data`, an attribute's JSON, with only fields that hold what they may. */
export function runPropertiesFromData(data: string | null | undefined): Partial<TextRun> | null {
	if (!data || data.length > MAX_DATA) return null;
	try {
		const clean = readRun(JSON.parse(data)) as Partial<TextRun> | undefined;
		return clean && Object.keys(clean).length ? clean : null;
	} catch {
		return null;
	}
}

/** The same as JSON, as an inline object's `format` attribute holds it. */
export function runFormatFromData(data: string | null | undefined): string | null {
	const properties = runPropertiesFromData(data);
	return properties && JSON.stringify(properties);
}
