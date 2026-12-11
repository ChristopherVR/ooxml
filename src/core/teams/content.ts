import { detectOfficeKind, type OfficeKind } from './model';
import { markdownTable, type MarkdownTable } from './markdown-table';
export type { MarkdownTable } from './markdown-table';

export type ContentKind = OfficeKind | 'markdown' | 'website' | 'text';

/** Extension takes precedence, including for non-Office content. */
export function detectContentKind(name: string, mime?: string): ContentKind {
	const ext = name.split('.').pop()?.toLowerCase();
	if (ext === 'md' || ext === 'markdown') return 'markdown';
	if (ext === 'html' || ext === 'htm') return 'website';
	if (ext === 'txt' || ext === 'csv' || ext === 'json') return 'text';
	const office = detectOfficeKind(name);
	if (office !== 'other') return office;
	const type = mime?.split(';')[0]?.trim().toLowerCase();
	if (type === 'text/markdown') return 'markdown';
	if (type === 'text/html') return 'website';
	if (type === 'text/plain') return 'text';
	return detectOfficeKind(name, mime);
}

/** Only web URLs and origin-relative paths, with no credentials or control characters. */
export function contentUrl(value: string | undefined, base: string): string | null {
	if (!value || /[\u0000-\u0020\u007f\\]/u.test(value)) return null;
	if (!/^(https?:\/\/|\/(?!\/))/iu.test(value)) return null;
	try {
		const url = new URL(value, base);
		return /^https?:$/u.test(url.protocol) && !url.username && !url.password ? url.href : null;
	} catch {
		return null;
	}
}

/** Bounded streamed reads, shared by every content renderer. No server token is forwarded. */
export async function readContent(
	url: string,
	signal: AbortSignal,
	maxBytes: number,
	doFetch: typeof fetch = globalThis.fetch,
): Promise<Uint8Array> {
	const response = await doFetch(url, {
		signal,
		credentials: 'omit',
		referrerPolicy: 'no-referrer',
	});
	if (!response.ok) throw new Error(`Could not load content (${response.status})`);
	const reader = response.body?.getReader();
	if (!reader) throw new Error('Content streaming is unavailable');
	const chunks: Uint8Array[] = [];
	let size = 0;
	try {
		if (Number(response.headers.get('content-length')) > maxBytes)
			throw new Error('Content is too large to preview');
		while (true) {
			const { value, done } = await reader.read();
			if (done) break;
			size += value.byteLength;
			if (size > maxBytes) throw new Error('Content is too large to preview');
			chunks.push(value);
		}
	} catch (error) {
		await reader.cancel().catch(() => {});
		throw error;
	} finally {
		reader.releaseLock();
	}
	const bytes = new Uint8Array(size);
	let offset = 0;
	for (const chunk of chunks) {
		bytes.set(chunk, offset);
		offset += chunk.byteLength;
	}
	return bytes;
}

export interface MarkdownBlock {
	kind: 'heading' | 'paragraph' | 'code' | 'quote' | 'list' | 'table';
	text: string;
	level: number;
	checked?: boolean;
	ordinal?: number;
	table?: MarkdownTable;
}

/** Resolve Markdown links against their file, without expanding the embedding URL policy. */
export function markdownUrl(value: string, base: string): string | null {
	if (!value || /[\u0000-\u0020\u007f\\]/u.test(value) || value.startsWith('//')) return null;
	if (/^[a-z][a-z\d+.-]*:/iu.test(value) && !/^https?:\/\//iu.test(value)) return null;
	if (!contentUrl(base, base)) return null;
	try {
		return contentUrl(new URL(value, base).href, base);
	} catch {
		return null;
	}
}

export interface MarkdownInline {
	kind: 'text' | 'strong' | 'emphasis' | 'code' | 'link';
	text: string;
	url?: string;
}

/** Flat inline subset; no embedded HTML, images or automatic resource requests. */
export function markdownInline(text: string, base: string): MarkdownInline[] {
	const tokens: MarkdownInline[] = [];
	// Each repeated class excludes the bracket that could start another match
	// (link text stops at `[`, a URL at `(`), so a failed attempt never rescans
	// the text the next attempt starts in and matching stays linear.
	const syntax = /`([^`]+)`|\*\*([^*]+)\*\*|\*([^*]+)\*|\[([^[\]]+)\]\(([^\s()]+)\)/gu;
	let offset = 0;
	for (const match of text.matchAll(syntax)) {
		if (match.index > offset) tokens.push({ kind: 'text', text: text.slice(offset, match.index) });
		if (match[1]) tokens.push({ kind: 'code', text: match[1] });
		else if (match[2]) tokens.push({ kind: 'strong', text: match[2] });
		else if (match[3]) tokens.push({ kind: 'emphasis', text: match[3] });
		else {
			const url = markdownUrl(match[5]!, base);
			tokens.push(url ? { kind: 'link', text: match[4]!, url } : { kind: 'text', text: match[0] });
		}
		offset = match.index + match[0].length;
	}
	if (offset < text.length) tokens.push({ kind: 'text', text: text.slice(offset) });
	return tokens;
}

function fenceMarkerWidth(text: string, indent: number): number {
	const mark = text[0];
	if (indent > 3 || (mark !== '`' && mark !== '~')) return 0;
	let width = 1;
	while (text[width] === mark) width++;
	return width >= 3 ? width : 0;
}

function blockLabel(text: string, horizontal = false): string {
	const label = horizontal ? text.replace(/^[ \t]+/u, '') : text.trimStart();
	return label || text.slice(-1);
}

/** A deliberately small Markdown subset. Raw HTML stays text; never emits HTML strings. */
export function markdownBlocks(source: string): MarkdownBlock[] {
	const blocks: MarkdownBlock[] = [];
	const lines = source.replace(/\r\n?/gu, '\n').split('\n');
	let code: string[] | null = null;
	let fence: string | undefined;
	let fenceWidth = 0;
	for (let index = 0; index < lines.length; index++) {
		const line = lines[index]!;
		const trimmed = line.trimStart();
		const indent = line.length - trimmed.length;
		const markerWidth = fenceMarkerWidth(trimmed, indent);
		if (code) {
			if (markerWidth >= fenceWidth && trimmed[0] === fence && !trimmed.slice(markerWidth).trim()) {
				blocks.push({ kind: 'code', text: code.join('\n'), level: 0 });
				code = null;
			} else code.push(line);
			continue;
		}
		if (markerWidth) {
			code = [];
			fence = trimmed[0];
			fenceWidth = markerWidth;
			continue;
		}
		if (!trimmed) continue;
		const headingMark = /^(#{1,6})\s/u.exec(line);
		const heading = headingMark ? blockLabel(line.slice(headingMark[0].length)) : '';
		const list = /^[-*+]\s/u.test(trimmed) ? blockLabel(trimmed.slice(2)) : '';
		const orderedMark = /^ {0,3}(\d{1,9})[.)][ \t]/u.exec(line);
		const ordered = orderedMark ? blockLabel(line.slice(orderedMark[0].length), true) : '';
		const table =
			!heading && !list && !ordered && !/^>\s?/u.test(line) ? markdownTable(lines, index) : null;
		if (table) {
			blocks.push({ kind: 'table', text: '', level: 0, table: table.table });
			index = table.end;
			continue;
		}
		if (heading && headingMark)
			blocks.push({ kind: 'heading', text: heading, level: headingMark[1]!.length });
		else if (ordered && orderedMark)
			blocks.push({ kind: 'list', text: ordered, level: 0, ordinal: Number(orderedMark[1]) });
		else if (list) {
			const task = /^\[([ xX\t])\]\s/u.exec(list);
			const label = task ? blockLabel(list.slice(task[0].length)) : '';
			blocks.push(
				task && label
					? { kind: 'list', text: label, level: 0, checked: /x/iu.test(task[1]!) }
					: { kind: 'list', text: list, level: 0 },
			);
		} else if (/^>\s?/u.test(line))
			blocks.push({ kind: 'quote', text: line.replace(/^>\s?/u, ''), level: 0 });
		else blocks.push({ kind: 'paragraph', text: line, level: 0 });
	}
	if (code) blocks.push({ kind: 'code', text: code.join('\n'), level: 0 });
	return blocks;
}
