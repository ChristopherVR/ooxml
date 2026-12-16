import type { LabelDimensions } from 'ooxml-core/docx/mail-merge';
import type { MailingsLabel } from './strings';

export type LabelUnit = 'in' | 'cm';

const SVG = 'http://www.w3.org/2000/svg';
const W = 340;
/** The tallest the sheet's corner is drawn; a wide corner leaves a shorter picture. */
const MAX_HEIGHT = 236;
const LEFT = 82;
const TOP = 40;
const RIGHT = 70;
const BOTTOM = 26;
let clips = 0;

function node<K extends keyof SVGElementTagNameMap>(
	name: K,
	attributes: Record<string, string | number>,
	text?: string,
): SVGElementTagNameMap[K] {
	const element = document.createElementNS(SVG, name);
	for (const [key, value] of Object.entries(attributes)) element.setAttribute(key, String(value));
	if (text !== undefined) element.textContent = text;
	return element;
}

const finite = (value: number) => (Number.isFinite(value) && value > 0 ? value : 0);

/**
 * The top left corner of the sheet, as Word's Label Details draws it: the page edge, the first
 * labels across and down, and the top margin, side margin, pitches, label width and height marked
 * with their names. Values that cannot be drawn (empty, negative) draw as zero.
 */
export function labelPreview(
	d: LabelDimensions,
	t: (label: MailingsLabel) => string,
	unit: LabelUnit,
): SVGSVGElement {
	const top = finite(d.topMargin);
	const side = finite(d.sideMargin);
	const width = finite(d.width);
	const height = finite(d.height);
	const across = Math.max(1, Math.min(2, Math.floor(finite(d.across)) || 1));
	const down = Math.max(1, Math.min(2, Math.floor(finite(d.down)) || 1));
	const hPitch = Math.max(width, finite(d.horizontalPitch));
	const vPitch = Math.max(height, finite(d.verticalPitch));
	const pageWidth = finite(d.pageWidth);
	const pageHeight = finite(d.pageHeight);
	const regionWidth = Math.max(side + (across - 1) * hPitch + width * 1.15, 1);
	const regionHeight = Math.max(top + (down - 1) * vPitch + height * 1.15, 1);
	const drawWidth = W - LEFT - RIGHT;
	const scale = Math.min(drawWidth / regionWidth, (MAX_HEIGHT - TOP - BOTTOM) / regionHeight);
	const drawHeight = Math.max(60, regionHeight * scale);
	const H = TOP + drawHeight + BOTTOM;
	const x = (value: number) => LEFT + value * scale;
	const y = (value: number) => TOP + value * scale;
	const svg = node('svg', {
		viewBox: `0 0 ${W} ${H}`,
		width: W,
		height: H,
		role: 'img',
		'font-size': 9,
		fill: 'currentColor',
	});
	const twipsPerUnit = unit === 'in' ? 1440 : 1440 / 2.54;
	const amount = (value: number) =>
		`${Math.round((finite(value) / twipsPerUnit) * 100) / 100} ${t(unit)}`;
	svg.setAttribute(
		'aria-label',
		[
			t('Label preview'),
			`${t('Top margin')} ${amount(d.topMargin)}`,
			`${t('Side margin')} ${amount(d.sideMargin)}`,
			`${t('Label width')} ${amount(d.width)}`,
			`${t('Label height')} ${amount(d.height)}`,
			`${t('Number across')} ${finite(d.across)}`,
			`${t('Number down')} ${finite(d.down)}`,
		].join(', '),
	);
	const clipId = `dve-label-preview-${++clips}`;
	const clip = node('clipPath', { id: clipId });
	clip.append(node('rect', { x: LEFT, y: TOP, width: drawWidth + 8, height: drawHeight + 8 }));
	const sheet = node('g', { 'clip-path': `url(#${clipId})` });
	sheet.append(
		node('rect', {
			x: LEFT,
			y: TOP,
			width: Math.max(0, pageWidth * scale),
			height: Math.max(0, pageHeight * scale),
			fill: 'var(--surface, #fff)',
			stroke: 'currentColor',
			'stroke-width': 1,
		}),
	);
	for (let row = 0; row < down; row++)
		for (let column = 0; column < across; column++)
			sheet.append(
				node('rect', {
					x: x(side + column * hPitch),
					y: y(top + row * vPitch),
					width: width * scale,
					height: height * scale,
					rx: 3,
					fill: 'none',
					stroke: 'currentColor',
					'stroke-dasharray': row || column ? '3 2' : '',
				}),
			);
	svg.append(clip, sheet);
	const horizontal = (from: number, to: number, at: number, label: MailingsLabel) => {
		if (to - from < 1) return;
		svg.append(
			node('path', {
				d: `M${from} ${at}H${to}M${from} ${at - 3}v6M${to} ${at - 3}v6`,
				stroke: 'currentColor',
				fill: 'none',
			}),
			node('text', { x: (from + to) / 2, y: at - 3, 'text-anchor': 'middle' }, t(label)),
		);
	};
	const vertical = (from: number, to: number, at: number, label: MailingsLabel, textY: number) => {
		if (to - from < 1) return;
		const start = at < LEFT;
		svg.append(
			node('path', {
				d: `M${at} ${from}V${to}M${at - 3} ${from}h6M${at - 3} ${to}h6`,
				stroke: 'currentColor',
				fill: 'none',
			}),
			node(
				'text',
				{ x: start ? at - 5 : at + 5, y: textY + 3, 'text-anchor': start ? 'end' : 'start' },
				t(label),
			),
		);
	};
	const labelLeft = x(side);
	const labelTop = y(top);
	horizontal(LEFT, labelLeft, TOP - 8, 'Side margin');
	if (finite(d.across) > 1) horizontal(labelLeft, x(side + hPitch), TOP - 24, 'Horizontal pitch');
	horizontal(labelLeft, labelLeft + width * scale, labelTop + (height * scale) / 2, 'Width');
	const marginMiddle = (TOP + labelTop) / 2;
	vertical(TOP, labelTop, LEFT - 8, 'Top margin', marginMiddle);
	const heightMiddle = Math.max(labelTop + (height * scale) / 2, marginMiddle + 11);
	vertical(labelTop, labelTop + height * scale, LEFT - 8, 'Height', heightMiddle);
	if (finite(d.down) > 1) {
		const at = Math.min(W - RIGHT + 6, x(side + (across - 1) * hPitch + width) + 8);
		vertical(labelTop, y(top + vPitch), at, 'Vertical pitch', (labelTop + y(top + vPitch)) / 2);
	}
	svg.append(
		node(
			'text',
			{ x: LEFT, y: H - 8 },
			`${t('Number across')}: ${finite(d.across)}   ${t('Number down')}: ${finite(d.down)}`,
		),
	);
	return svg;
}
