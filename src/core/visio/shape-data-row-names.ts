/** A row name derived from a label, as Visio's Define Shape Data dialog does. */
export function visioShapeDataRowName(label: string, taken: Iterable<string> = []): string {
	const used = new Set([...taken].map((name) => name.toLowerCase()));
	let base = label.normalize('NFKD').replace(/[^\w]+/g, '_');
	let start = 0;
	let end = base.length;
	while (start < end && base[start] === '_') start++;
	while (end > start && base[end - 1] === '_') end--;
	base = base.slice(start, end).slice(0, 48);
	if (!base) base = 'Property';
	if (/^\d/.test(base)) base = `_${base}`;
	let name = base;
	for (let index = 2; used.has(name.toLowerCase()); index++) name = `${base}_${index}`;
	return name;
}

/** Deduplicate each linked column's Prop row name in column order. */
export function linkedRowNames(names: readonly string[]): string[] {
	const taken: string[] = [];
	for (const name of names) taken.push(visioShapeDataRowName(name, taken));
	return taken;
}
