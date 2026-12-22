// PDF files whose tables or trailers send a reader to the same bytes many times.

const latin = (text: string) => {
	const bytes = new Uint8Array(text.length);
	for (let at = 0; at < text.length; at++) bytes[at] = text.charCodeAt(at);
	return bytes;
};

/** `count` pages whose table entries all point at one object of another number, `size` values long. */
export function kidsAtOneObjectPdf(count: number, size: number): Uint8Array {
	let out = '%PDF-1.7\n';
	const offsets: number[] = [];
	const add = (body: string) => {
		offsets.push(out.length);
		out += `${offsets.length} 0 obj\n${body}\nendobj\n`;
	};
	add('<< /Type /Catalog /Pages 2 0 R >>');
	const kids = Array.from({ length: count }, (_, index) => `${index + 4} 0 R`);
	add(`<< /Type /Pages /Kids [${kids.join(' ')}] >>`);
	add(`[${'1 '.repeat(size)}]`);
	const row = (offset: number) => `${String(offset).padStart(10, '0')} 00000 n \n`;
	const start = out.length;
	out += `xref\n0 ${count + 4}\n0000000000 65535 f \n${offsets.map(row).join('')}${row(offsets[2]!).repeat(count)}`;
	return latin(`${out}trailer\n<< /Size ${count + 4} /Root 1 0 R >>\nstartxref\n${start}\n%%EOF`);
}

/** An object stream that its own table, or the reference to its filter, places inside itself. */
export function selfHeldStreamPdf(filter: boolean): Uint8Array {
	const body = '%PDF-1.7\n';
	const stream = `2 0 obj\n<< /Type /ObjStm /N 1 /First 4 ${filter ? '/Filter 1 0 R ' : ''}/Length 8 >>\nstream\n1 0 << >>\nendstream\nendobj\n`;
	const at = body.length + stream.length;
	const row = (type: number, value: number) => String.fromCharCode(type, 0, value, 0);
	const rows = row(0, 0) + row(2, 2) + (filter ? row(1, body.length) : row(2, 2)) + row(1, at);
	return latin(
		`${body}${stream}3 0 obj\n<< /Type /XRef /W [1 2 1] /Size 4 /Root 1 0 R /Length ${rows.length} >>\nstream\n${rows}\nendstream\nendobj\nstartxref\n${at}\n%%EOF`,
	);
}

/** Trailers that each start another before they end, in a file without a table. */
export const trailersPdf = (count: number): Uint8Array =>
	latin(`%PDF-1.7\n${'trailer << /A '.repeat(count)}`);
