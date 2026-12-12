import { parseHeaderFooter, type HeaderFooterField } from '../layout/header-footer';
import type { PageSetup } from '../model';
import { NS, attr, child } from './odf';
import { cellText } from './read-cell';
import { inline } from './write-text';

const fields: Record<HeaderFooterField, [string, string]> = {
	page: ['page-number', '&P'],
	pages: ['page-count', '&N'],
	sheet: ['sheet-name', '&A'],
	file: ['file-name', '&F'],
	date: ['date', '&D'],
	time: ['time', '&T'],
};
const codes = new Map(Object.values(fields));
const positions = [
	['left', '&L'],
	['center', '&C'],
	['right', '&R'],
] as const;
const regions = [
	['header', 'header'],
	['header-left', 'evenHeader'],
	['footer', 'footer'],
	['footer-left', 'evenFooter'],
] as const;

export function readPageText(master: Element, page: PageSetup, warn: (s: string) => void) {
	for (const [tag, key] of regions) {
		const el = child(master, NS.style, tag);
		if (!el || attr(el, NS.style, 'display') === 'false') continue;
		let text = '';
		const read = (part: Element) => {
			const value = cellText(part, undefined, undefined, codes);
			if (value.truncated) warn('Some header or footer text was truncated.');
			return value.text;
		};
		for (const [position, code] of positions) {
			const region = child(el, NS.style, `region-${position}`);
			if (region) text += code + read(region);
		}
		page[key] = text || read(el);
		if (tag.endsWith('-left')) page.differentOddEven = true;
	}
}

export function writePageText(page: PageSetup, loss: Set<string>): string {
	let xml = '';
	if (page.firstHeader || page.firstFooter || page.differentFirst)
		loss.add('Separate first-page headers and footers are not saved in .ods.');
	if (page.margins && (page.header || page.footer || page.evenHeader || page.evenFooter))
		loss.add('Header and footer spacing may differ in .ods.');
	for (const [tag, key] of regions) {
		const even = tag.endsWith('-left');
		if (even && !page.differentOddEven) continue;
		const text = page[key];
		if (!even && !text && !page.differentOddEven) continue;
		const { sections } = parseHeaderFooter(text ?? '');
		let body = '';
		for (const [position] of positions) {
			let content = '';
			for (const token of sections[position]) {
				if (token.type === 'text') content += inline(token.value);
				else if (token.type === 'field') {
					const [name] = fields[token.field];
					const adjust = token.offset ? ` text:page-adjust="${token.offset}"` : '';
					content += `<text:${name}${adjust}/>`;
				} else loss.add('Some header and footer formatting or objects are not saved in .ods.');
			}
			if (content)
				body += `<style:region-${position}><text:p>${content}</text:p></style:region-${position}>`;
		}
		xml += `<style:${tag}>${body || '<text:p/>'}</style:${tag}>`;
	}
	return xml;
}
