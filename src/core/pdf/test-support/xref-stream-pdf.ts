/**
 * A tiny PDF whose only cross-reference data is a stream with these `/W` and `/Index` entries and
 * one byte of row data, so a reader trusts the dictionary for how many entries the stream holds.
 */
export function xrefStreamPdf(widths: string, index: string): Uint8Array {
	const head =
		'%PDF-1.5\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n' +
		'2 0 obj\n<< /Type /Pages /Kids [] /Count 0 >>\nendobj\n';
	const xref =
		`3 0 obj\n<< /Type /XRef /Size 4 /W [${widths}] /Index [${index}] /Root 1 0 R /Length 1 >>\n` +
		`stream\nA\nendstream\nendobj\nstartxref\n${head.length}\n%%EOF\n`;
	return new TextEncoder().encode(head + xref);
}
