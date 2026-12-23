import type { TextRun } from '../index';
import type { MarkSpec } from 'prosemirror-model';
import { ligatureStyle } from './ligature-style';
import { textEffectStyle, typographyStyle } from './text-effect-style';
import { characterBorderStyle } from './character-border';
import { runPropertiesFromData } from './run-properties-data';
import { jsonOf } from './json-values';

/**
 * Run properties modeled by docx-core that have no dedicated editor control yet. They travel
 * through the editor as one opaque mark so editing text never drops them from the model (and
 * so the writer never strips them from the source XML).
 */
export const extraRunFields = [
	'fieldInstanceId',
	'fieldFlags',
	'restoredRunPropertiesXml',
	'sourceRunPropertiesXml',
	'revisionSessionId',
	'formattingSessionId',
	'formatRevision',
	'insertion',
	'fontFamilyHAnsi',
	'fontHAnsiInherited',
	'fontFamilyEastAsia',
	'fontHint',
	'fontFamilyComplexScript',
	'fontSizeComplexScript',
	'forceComplexScript',
	'boldComplexScript',
	'italicComplexScript',
	'caps',
	'smallCaps',
	'doubleStrike',
	'outline',
	'shadow',
	'emboss',
	'imprint',
	'vanish',
	'noProof',
	'underlineStyle',
	'underlineColor',
	'underlineColorTheme',
	'characterSpacingTwips',
	'snapToGrid',
	'textScalePercent',
	'fitText',
	'emphasis',
	'eastAsianLayout',
	'ligatures',
	'numSpacing',
	'numForm',
	'textShadow',
	'textGlow',
	'textReflection',
	'textOutline',
	'textFill',
	'stylisticSets',
	'contextualAlternates',
	'kerningHalfPoints',
	'positionHalfPoints',
	'textBorder',
	'shadingFill',
	'shadingThemeFill',
	'colorTheme',
	'fontTheme',
	'symbol',
	'symbols',
	'positionalTab',
	'literalSoftHyphens',
] as const satisfies readonly (keyof TextRun)[];

/**
 * Toggles that have their own editor marks, carried here only when explicitly off
 * (`w:val="0"`, which cancels a style's bold, italic, strikethrough or underline).
 */
export const explicitOffFields = ['bold', 'italic', 'strike', 'underline'] as const;

export type ExtraRunProperties = Pick<
	TextRun,
	(typeof extraRunFields)[number] | (typeof explicitOffFields)[number] | 'revision'
>;

export function extraRunProperties(run: TextRun): ExtraRunProperties | undefined {
	const extra: Record<string, unknown> = {};
	for (const field of extraRunFields) if (run[field] !== undefined) extra[field] = run[field];
	for (const field of explicitOffFields) if (run[field] === false) extra[field] = false;
	if (run.revision?.kind === 'formatChange') extra.revision = run.revision;
	return Object.keys(extra).length ? (extra as ExtraRunProperties) : undefined;
}

const cssColor = (value: unknown): string | undefined =>
	typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value) ? value : undefined;

/** CSS positions emphasis above horizontal text or to the right of vertical text. */
export function emphasisStyle(mark: TextRun['emphasis']): string {
	switch (mark) {
		case 'none':
			return 'text-emphasis-style:none';
		case 'comma':
			return 'text-emphasis-style:filled sesame;text-emphasis-position:over right';
		case 'circle':
			return 'text-emphasis-style:open circle;text-emphasis-position:over right';
		case 'dot':
		case 'underDot':
			return `text-emphasis-style:filled dot;text-emphasis-position:${mark === 'dot' ? 'over' : 'under'} right`;
		default:
			return '';
	}
}

/** The CSS the editing surface draws a run's extra properties with. */
export function extraRunStyle(props: ExtraRunProperties): string {
	const css: string[] = [];
	if (props.emphasis) css.push(emphasisStyle(props.emphasis));
	if (!props.fitText && props.eastAsianLayout?.vert && !props.eastAsianLayout.combine)
		css.push(
			'display:inline-block;writing-mode:vertical-rl;text-orientation:sideways;transform:rotate(180deg)',
		);
	if (props.ligatures) css.push(ligatureStyle(props.ligatures));
	if (props.caps) css.push('text-transform:uppercase');
	if (props.smallCaps) css.push('font-variant-caps:small-caps');
	const effect = textEffectStyle(props);
	if (effect) css.push(effect);
	css.push(...typographyStyle(props));
	const decorations: string[] = [];
	if (props.underlineStyle) decorations.push('underline');
	if (props.doubleStrike) decorations.push('line-through');
	if (decorations.length) css.push(`text-decoration-line:${decorations.join(' ')}`);
	if (props.doubleStrike) css.push('text-decoration-style:double');
	else if (props.underlineStyle === 'double') css.push('text-decoration-style:double');
	else if (props.underlineStyle && /dot/i.test(props.underlineStyle))
		css.push('text-decoration-style:dotted');
	else if (props.underlineStyle && /dash/i.test(props.underlineStyle))
		css.push('text-decoration-style:dashed');
	else if (props.underlineStyle && /wav/i.test(props.underlineStyle))
		css.push('text-decoration-style:wavy');
	const underlineColor = cssColor(props.underlineColor);
	if (underlineColor) css.push(`text-decoration-color:${underlineColor}`);
	if (typeof props.characterSpacingTwips === 'number')
		css.push(`letter-spacing:${(props.characterSpacingTwips / 20).toFixed(2)}pt`);
	if (typeof props.positionHalfPoints === 'number')
		css.push(`vertical-align:${props.positionHalfPoints / 2}pt`);
	if (props.kerningHalfPoints === 0) css.push('font-kerning:none');
	const shading = cssColor(props.shadingFill);
	if (shading) css.push(`background-color:${shading}`);
	const border = characterBorderStyle(props.textBorder);
	if (border) css.push(border);
	if (props.vanish) css.push('opacity:0.45;text-decoration:underline dotted');
	return css.join(';');
}

export const runPropertiesMark: MarkSpec = {
	attrs: { props: { default: null } },
	parseDOM: [
		{
			tag: 'span[data-run-props]',
			getAttrs: (el) => ({ props: runPropertiesFromData((el as HTMLElement).dataset.runProps) }),
		},
	],
	toDOM: (mark) => {
		const props = (mark.attrs.props ?? {}) as ExtraRunProperties;
		const revision = props.formatRevision ?? props.revision;
		const style = extraRunStyle(props);
		return [
			'span',
			{
				'data-run-props': jsonOf(props),
				...(props.vanish || revision
					? {
							class: [props.vanish ? 'dve-hidden-text' : '', revision ? 'dve-revision-format' : '']
								.filter(Boolean)
								.join(' '),
						}
					: {}),
				...(revision
					? {
							'data-revision-id': revision.id,
							'data-author': revision.author,
							...(revision.date ? { 'data-date': revision.date } : {}),
						}
					: {}),
				...(style ? { style } : {}),
			},
			0,
		];
	},
};
