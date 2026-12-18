import type { NodeSpec } from 'prosemirror-model';
import { parseRuby, type RubyGuide } from '../ruby';
import { parseXml } from '../xml';
import { inlineRunFormattingAttrs, inlineRunPropertiesDomAttrs } from './inline-run-properties';
import { runFormatFromData } from './run-properties-data';

const alignment = {
	center: 'center',
	left: 'start',
	right: 'start',
	rightVertical: 'center',
	distributeLetter: 'space-between',
	distributeSpace: 'space-around',
};

/** The two tiers must move, copy and delete together, even when a selection spans the guide. */
export const rubyNodeSpec: NodeSpec = {
	group: 'inline',
	inline: true,
	atom: true,
	selectable: true,
	attrs: { ...inlineRunFormattingAttrs, guide: {}, format: { default: null } },
	leafText: (node) => String(node.attrs.guide.base),
	parseDOM: [
		{
			tag: 'ruby[data-docx-ruby]',
			getAttrs: (el) => {
				try {
					const root = parseXml(el.getAttribute('data-docx-ruby') ?? '').documentElement;
					const guide = root && parseRuby(root);
					if (!guide) return false;
					return { guide, format: runFormatFromData(el.getAttribute('data-run-properties')) };
				} catch {
					return false;
				}
			},
		},
	],
	toDOM(node) {
		const guide: RubyGuide = node.attrs.guide;
		const style = [`ruby-align:${alignment[guide.alignment ?? 'center']}`];
		if (guide.alignment === 'right') style.push('text-align:right');
		if (guide.alignment === 'rightVertical') style.push('ruby-position:inter-character');
		if (guide.baseSizePt) style.push(`font-size:${Number(guide.baseSizePt)}pt`);
		return [
			'ruby',
			{
				...inlineRunPropertiesDomAttrs(node),
				'data-docx-ruby': guide.sourceXml,
				contenteditable: 'false',
				style: style.join(';'),
				...(guide.language ? { lang: guide.language } : {}),
			},
			String(guide.base),
			[
				'rt',
				guide.sizePt ? { style: `font-size:${Number(guide.sizePt)}pt` } : {},
				String(guide.annotation),
			],
		];
	},
};
