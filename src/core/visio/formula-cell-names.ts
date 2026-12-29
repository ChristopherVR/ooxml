const NUMBERED = /^(scratch|connections|controls)\.([a-z]+?)(\d+)$/;
const NAMED = /^(connections|controls)\.row_(\d+)(?:\.([a-z]+))?$/;
/** Sections of a file under the name formulas use. */
const SECTIONS: Readonly<Record<string, string>> = {
	Property: 'Prop',
	Connection: 'Connections',
	Control: 'Controls',
};

/**
 * One lower-case name for a cell that formulas can write in several ways: `User.Cost.Value` is
 * `User.Cost`, `Controls.X1` and `Controls.Row_1.X` are `Controls.Row_1`, and `Connections.Row_1.Y`
 * is `Connections.Y1`.
 */
export function canonicalCellName(cell: string): string {
	const name = cell.toLowerCase();
	const dot = name.indexOf('.');
	if (dot < 0) return name;
	switch (name.slice(0, dot)) {
		case 'user':
		case 'prop':
			return name.endsWith('.value') && name.indexOf('.', dot + 1) > 0 ? name.slice(0, -6) : name;
		case 'controls': {
			const numbered = NUMBERED.exec(name);
			const full = numbered ? `controls.row_${numbered[3]}.${numbered[2]}` : name;
			return full.endsWith('.x') ? full.slice(0, -2) : full;
		}
		case 'connections': {
			const named = NAMED.exec(name);
			return named ? `connections.${named[3] ?? 'x'}${named[2]}` : name;
		}
	}
	return name;
}

/** How formulas name a cell in a row of `section`, by the position `ix` or by its own name. */
export function sectionCellName(
	section: string,
	sectionIx: string | undefined,
	ix: string | undefined,
	rowName: string | undefined,
	cell: string,
): string {
	if (section === 'Geometry') return `Geometry${Number(sectionIx ?? '0') + 1}.${cell}${ix ?? '0'}`;
	const prefix = SECTIONS[section] ?? section;
	const number = Number(ix ?? '0') + 1;
	if (prefix === 'Scratch') return `Scratch.${cell}${number}`;
	if (prefix === 'Controls') {
		const row = `Controls.${rowName ?? `Row_${number}`}`;
		return cell === 'X' ? row : `${row}.${cell}`;
	}
	// Visio's own masters name their connection points and save them without IX.
	if (prefix === 'Connections')
		return rowName !== undefined && ix === undefined
			? `Connections.${rowName}.${cell}`
			: `Connections.${cell}${number}`;
	const row = `${prefix}.${rowName ?? ix ?? '0'}`;
	return cell === 'Value' && (prefix === 'User' || prefix === 'Prop') ? row : `${row}.${cell}`;
}
