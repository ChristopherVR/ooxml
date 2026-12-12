/** Keep every input to conflict resolution. After repeated rebases the
 * submitted candidate and its ancestor can differ from the editor's own
 * bytes and the originally opened version. Use fixed archive paths. */
export async function conflictArchive(doc, conflict) {
	const { writeZipIncremental, officePackageKind } = await import('ooxml-core/opc');
	const parts = new Map();
	const add = (label, name, bytes) => {
		if (!(bytes instanceof Uint8Array)) throw new Error('Missing file version.');
		const suffix = officePackageKind(name) ? name.slice(name.lastIndexOf('.')) : '.bin';
		parts.set(label + suffix, bytes);
	};
	const differs = (a, b) => a.length !== b.length || a.some((value, i) => value !== b[i]);
	const baseline = doc.cloud?.baseline;
	if (baseline && differs(baseline, conflict.base.bytes))
		add('Originally opened', doc.cloud.file.name, baseline);
	add('Before conflicting edits', conflict.base.file.name, conflict.base.bytes);
	add('My edits', doc.name, doc.bytes);
	if (differs(doc.bytes, conflict.local))
		add('Combined before conflict', conflict.base.file.name, conflict.local);
	add('Cloud version', conflict.remote.file.name, conflict.remote.bytes);
	return {
		name: doc.name.replace(/\.[^./\\]+$/u, '') + ' (recovery).zip',
		bytes: await writeZipIncremental(null, parts, undefined, { extraStore: new Set(parts.keys()) }),
	};
}

const describe = (diff) => [
	...diff.changed.map((name) => `${name} (changed)`),
	...diff.added.map((name) => `${name} (added)`),
	...diff.removed.map((name) => `${name} (removed)`),
];

/**
 * The conflict dialog's Details: why combining stopped, then which package parts changed in
 * OneDrive and on this device. `comparison` is `{ remote, local }` from `diffOpcPackages`, or
 * `{ error }` when the packages could not be compared; the reasons are shown either way.
 */
export function conflictDetailsHtml(issues, comparison, escape) {
	const list = (title, names) =>
		names.length
			? `<p>${escape(title)}</p><ul>${names.map((name) => `<li><code>${escape(name)}</code></li>`).join('')}</ul>`
			: '';
	const why = list('Why the edits were not combined:', issues ?? []);
	if ('error' in comparison) {
		const { error } = comparison;
		const reason = error instanceof Error ? error.message : String(error);
		return `${why}<p>${escape(`Details are unavailable: ${reason}`)}</p>`;
	}
	const remote = describe(comparison.remote);
	const local = describe(comparison.local);
	return [
		why,
		remote.length
			? list('Changed in OneDrive since you opened the file:', remote)
			: '<p>OneDrive reported a newer version, but its content matches what you opened.</p>',
		list('Changed on this device:', local),
		list(
			'Changed in both:',
			remote.filter((name) => local.includes(name)),
		),
	].join('');
}
