import type { OfficeObjectKind } from './types';
import { escapeSvg, px, svgDocument, type OfficeObjectPicture } from './svg';

/** An object shown as an icon takes this room in Word, Excel and PowerPoint: 75 by 49 points. */
const WIDTH_PX = 100;
const MIN_HEIGHT_PX = 65;
const FONT_PX = 11;
const LINE_PX = 14;
/** About how many letters of the caption fit on one of its lines. */
const LINE_LETTERS = 16;
const MAX_LINES = 3;

/** The colour of each kind and the simple mark that stands for its content. */
const LOOKS: Readonly<Record<OfficeObjectKind, { color: string; mark: string }>> = {
	docx: { color: '#2b579a', mark: 'M42 13h16M42 18h16M42 23h16M42 28h10' },
	xlsx: { color: '#217346', mark: 'M42 13h16v16h-16zM42 18.3h16M42 23.6h16M47.3 13v16M52.6 13v16' },
	pptx: { color: '#b7472a', mark: 'M42 14h16v10h-16zM50 24v5M46 29h8' },
	vsdx: { color: '#3955a3', mark: 'M42 13h6v5h-6zM52 24h6v5h-6zM45 18v8.5h7' },
};

/** The caption in lines that fit under the icon; what does not fit ends in an ellipsis. */
export function captionLines(caption: string): string[] {
	const lines: string[] = [];
	let line = '';
	for (const word of caption.trim().split(/\s+/)) {
		let rest = word;
		while (rest) {
			const joined = line ? `${line} ${rest}` : rest;
			if ([...joined].length <= LINE_LETTERS) {
				line = joined;
				break;
			}
			if (line) {
				lines.push(line);
				line = '';
				continue;
			}
			const letters = [...rest];
			lines.push(letters.slice(0, LINE_LETTERS).join(''));
			rest = letters.slice(LINE_LETTERS).join('');
		}
	}
	if (line) lines.push(line);
	if (lines.length <= MAX_LINES) return lines;
	const last = [...(lines[MAX_LINES - 1] ?? '')].slice(0, LINE_LETTERS - 1).join('');
	return [...lines.slice(0, MAX_LINES - 1), `${last}\u2026`];
}

/** An icon for an object of `kind` with its caption below, on a transparent ground. */
export function officeObjectIcon(kind: OfficeObjectKind, caption: string): OfficeObjectPicture {
	const { color, mark } = LOOKS[kind];
	const lines = captionLines(caption);
	const text = lines
		.map(
			(line, index) =>
				`<text x="50" y="${px(49 + index * LINE_PX)}" text-anchor="middle">${escapeSvg(line)}</text>`,
		)
		.join('');
	return svgDocument(
		`<path d="M36 3h21l8 8v26h-29z" fill="#ffffff" stroke="${color}" stroke-width="1.5"/>` +
			`<path d="M57 3v8h8" fill="none" stroke="${color}" stroke-width="1.5"/>` +
			`<path d="${mark}" fill="none" stroke="${color}" stroke-width="1.5"/>` +
			`<g font-family="'Segoe UI', Arial, sans-serif" font-size="${FONT_PX}" fill="#1f1f1f">${text}</g>`,
		{ x: 0, y: 0, w: WIDTH_PX, h: Math.max(MIN_HEIGHT_PX, 42 + lines.length * LINE_PX) },
		'none',
	);
}
