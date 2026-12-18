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
import { isLigatures } from '../ligatures';
import type { TextRun } from '../model';
import { isNumberForm, isNumberSpacing } from '../number-typography';
import { isWordUnderlineStyle } from '../underline';
import { parseXml } from '../xml';
import { controlFromValue } from './content-control-spans';

/** A field's value as it may be kept, or undefined when it is not one. */
type Reader = (value: unknown) => unknown;

const MAX_DATA = 4 * 1024 * 1024;
const MAX_XML = 1024 * 1024;

const flag: Reader = (value) => (typeof value === 'boolean' ? value : undefined);
const on: Reader = (value) => (value === true ? true : undefined);
const within =
	(low: number, high: number): Reader =>
	(value) =>
		typeof value === 'number' && value >= low && value <= high ? value : undefined;
const text =
	(max: number): Reader =>
	(value) =>
		typeof value === 'string' && value.length <= max ? value : undefined;
const oneOf =
	(...values: readonly string[]): Reader =>
	(value) =>
		typeof value === 'string' && values.includes(value) ? value : undefined;
const when =
	(test: (value: unknown) => boolean): Reader =>
	(value) =>
		test(value) ? value : undefined;
const matching =
	(pattern: RegExp): Reader =>
	(value) =>
		typeof value === 'string' && pattern.test(value) ? value : undefined;
const list =
	(max: number, item: Reader): Reader =>
	(value) =>
		Array.isArray(value) && value.length <= max
			? value.map(item).filter((entry) => entry !== undefined)
			: undefined;

/** An object rebuilt from `fields`, or undefined when a `required` one is missing. */
const object =
	(fields: Record<string, Reader>, required: readonly string[] = []): Reader =>
	(value) => {
		if (typeof value !== 'object' || value === null || Array.isArray(value)) return undefined;
		const clean: Record<string, unknown> = {};
		for (const [key, read] of Object.entries(fields)) {
			const kept = Object.hasOwn(value, key)
				? read((value as Record<string, unknown>)[key])
				: undefined;
			if (kept !== undefined) clean[key] = kept;
		}
		return required.some((key) => clean[key] === undefined) ? undefined : clean;
	};

/** A property element kept as XML: what does not parse would make every later save fail. */
const xml =
	(root: string): Reader =>
	(value) => {
		if (typeof value !== 'string' || value.length > MAX_XML) return undefined;
		try {
			return parseXml(value).documentElement?.localName === root ? value : undefined;
		} catch {
			return undefined;
		}
	};

const color = matching(/^(?:auto|#?[0-9a-f]{6})$/i);
const name = text(255);
const session = matching(/^[0-9a-f]{1,8}$/i);
const integer: Reader = (value) =>
	Number.isSafeInteger(value) && Math.abs(value as number) <= 2 ** 32 ? value : undefined;
const points = within(0, 32_767);
const twips = within(-1_000_000, 1_000_000);
const emu = within(0, 2_147_483_647);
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
const info = object({ type: when(isStInfoTextType), value: text(1024) }, ['type', 'value']);
const control: Reader = (value) => controlFromValue(value, 'inline');
const token = matching(/^[A-Za-z0-9]{1,64}$/);

const SCENE_NUMBERS = [
	...['cameraFieldOfView', 'cameraZoom', 'cameraRotX', 'cameraRotY', 'cameraRotZ'],
	...['lightRigRotX', 'lightRigRotY', 'lightRigRotZ'],
	...['backdropAnchorX', 'backdropAnchorY', 'backdropAnchorZ'],
	...['backdropNormalX', 'backdropNormalY', 'backdropNormalZ'],
	...['backdropUpX', 'backdropUpY', 'backdropUpZ'],
];
const SHAPE_NUMBERS = [
	...['extrusionHeight', 'z', 'contourWidth', 'bevelTopWidth', 'bevelTopHeight'],
	...['bevelBottomWidth', 'bevelBottomHeight'],
];
const each = (keys: readonly string[], read: Reader) =>
	Object.fromEntries(keys.map((key) => [key, read]));
const coordinate = within(-(2 ** 53), 2 ** 53);

/** Every run property a copied run or inline object carries, with what it may hold. */
const FIELDS: { readonly [K in keyof TextRun]?: Reader } = {
	...each(
		[
			...['bold', 'italic', 'underline', 'strike', 'rtl', 'forceComplexScript'],
			...['boldComplexScript', 'italicComplexScript', 'caps', 'smallCaps', 'doubleStrike'],
			...['outline', 'shadow', 'emboss', 'imprint', 'vanish', 'noProof', 'snapToGrid'],
		],
		flag,
	),
	...each(['language', 'eastAsiaLanguage', 'bidiLanguage'], text(100)),
	...each(
		['fontFamily', 'fontFamilyHAnsi', 'fontFamilyEastAsia', 'fontFamilyComplexScript', 'style'],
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
	ligatures: when(isLigatures),
	numSpacing: when(isNumberSpacing),
	numForm: when(isNumberForm),
	textShadow: object({ blurRad: emu, dist: emu, dir: emu }, ['blurRad', 'dist', 'dir']),
	textGlow: object({ rad: emu }, ['rad']),
	textReflection: object({ blurRad: emu, dist: emu, endPos: emu, sy: integer }, [
		'blurRad',
		'dist',
		'endPos',
		'sy',
	]),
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
		10_000,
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
	literalSoftHyphens: (value) => (value === true ? true : list(10_000, integer)(value)),
	breakClear: when(isStBrClear),
	noteMark: oneOf('footnote', 'endnote'),
	noteSeparator: oneOf('separator', 'continuationSeparator'),
	field: object({ instr: text(32_767), simple: flag }, ['instr']),
	fieldInstanceId: text(1024),
	fieldFlags: object(each(['locked', 'dirty'], flag)),
	formField: object(
		{
			kind: oneOf('text', 'checkbox', 'dropDown'),
			name,
			...each(['enabled', 'calcOnExit'], flag),
			...each(['helpText', 'statusText'], info),
			textInput: object({
				type: when(isStFFTextType),
				default: text(32_767),
				maxLength: integer,
				format: name,
			}),
			checkBox: object({
				...each(['default', 'checked', 'sizeAuto'], flag),
				size: points,
			}),
			dropDown: object({ entries: list(1000, text(1024)), result: integer, default: integer }, [
				'entries',
			]),
			sourceXml: xml('ffData'),
		},
		['kind'],
	),
	commentIds: list(1000, name),
	contentControl: control,
	outerContentControls: list(32, control),
	link: object({
		href: text(8192),
		...each(['anchor', 'tooltip', 'relationshipId'], text(1024)),
	}),
	bidiControls: list(
		64,
		object({ kind: oneOf('dir', 'bdo'), direction: oneOf('ltr', 'rtl') }, ['kind', 'direction']),
	),
};
const readRun = object(FIELDS as Record<string, Reader>);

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
