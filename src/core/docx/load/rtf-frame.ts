import type { ParagraphFormatting } from '../model';
import { signedTwips, twips } from '../units';
import type { RtfControl } from './rtf-syntax';

type Frame = NonNullable<ParagraphFormatting['frame']>;
const settings = new Map<string, Frame>([
	['phcol', { hAnchor: 'text' }],
	['phmrg', { hAnchor: 'margin' }],
	['phpg', { hAnchor: 'page' }],
	['pvpara', { vAnchor: 'text' }],
	['pvmrg', { vAnchor: 'margin' }],
	['pvpg', { vAnchor: 'page' }],
	['posxl', { xAlign: 'left' }],
	['posxc', { xAlign: 'center' }],
	['posxr', { xAlign: 'right' }],
	['posxi', { xAlign: 'inside' }],
	['posxo', { xAlign: 'outside' }],
	['posyt', { yAlign: 'top' }],
	['posyc', { yAlign: 'center' }],
	['posyb', { yAlign: 'bottom' }],
	['posyil', { yAlign: 'inline' }],
	['posyin', { yAlign: 'inside' }],
	['posyout', { yAlign: 'outside' }],
	['nowrap', { wrap: 'notBeside' }],
	['wraparound', { wrap: 'around' }],
	['wrapdefault', { wrap: 'auto' }],
	['wraptight', { wrap: 'tight' }],
	['wrapthrough', { wrap: 'through' }],
]);

/** RTF positioned paragraphs. Group state shallow-copies paragraph attributes,
 * so replace the frame whenever a scoped control changes one axis. */
export function rtfFrame(para: ParagraphFormatting, { word, value }: RtfControl): void {
	const setting = settings.get(word);
	if (setting) {
		const frame = { ...para.frame, ...setting };
		if (setting.xAlign) delete frame.xTwips;
		if (setting.yAlign) delete frame.yTwips;
		para.frame = frame;
		return;
	}
	if (value === undefined || Math.abs(value) > 31680) return;
	switch (word) {
		case 'absw':
			if (value >= 0) para.frame = { ...para.frame, widthTwips: twips(value) };
			break;
		case 'absh':
			para.frame = {
				...para.frame,
				heightTwips: twips(Math.abs(value)),
				heightRule: value < 0 ? 'exact' : value === 0 ? 'auto' : 'atLeast',
			};
			break;
		case 'posx':
		case 'posnegx':
			para.frame = { ...para.frame, xTwips: signedTwips(value) };
			delete para.frame.xAlign;
			break;
		case 'posy':
		case 'posnegy':
			para.frame = { ...para.frame, yTwips: signedTwips(value) };
			delete para.frame.yAlign;
			break;
		case 'dxfrtext':
		case 'dfrmtxtx':
		case 'dfrmtxty':
			if (value < 0) return;
			para.frame = { ...para.frame };
			if (word !== 'dfrmtxty') para.frame.hSpaceTwips = twips(value);
			if (word !== 'dfrmtxtx') para.frame.vSpaceTwips = twips(value);
			break;
	}
}
