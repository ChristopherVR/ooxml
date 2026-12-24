// The whole versions a save conflict leaves the user with: their names as downloads, one archive of
// them all, and which package parts differ. No DOM; the dialog calls these on request.
import type { StorageConflict, StoredDocument } from 'ooxml-core/embedding';

/** `Report.docx` as `Report (latest version).docx`. */
export const nameWithNote = (name: string, note: string) =>
	/\.[^./\\]+$/u.test(name) ? name.replace(/(\.[^.]+)$/u, ` (${note})$1`) : `${name} (${note})`;

const differs = (a: Uint8Array, b: Uint8Array) =>
	a.length !== b.length || a.some((value, index) => value !== b[index]);

export interface ConflictVersions {
	conflict: StorageConflict;
	/** What the user saved: the name and content of the open document. */
	fileName: string;
	mine: Uint8Array;
	/** The version first opened, where the host keeps it. */
	opened?: Pick<StoredDocument, 'bytes'> & { file: { name: string } };
}

/**
 * Every version the conflict was made from, in one `.zip`. After repeated merges the candidate and
 * its ancestor can differ from what the user saved and first opened; those are included then.
 */
export async function conflictArchive({ conflict, fileName, mine, opened }: ConflictVersions) {
	const { writeZipIncremental, officePackageKind } = await import('ooxml-core/opc');
	const { base, local, remote } = conflict;
	const parts = new Map<string, Uint8Array>();
	const add = (label: string, name: string, bytes: Uint8Array) =>
		parts.set(
			label + (officePackageKind(name) ? name.slice(name.lastIndexOf('.')) : '.bin'),
			bytes,
		);
	if (opened && differs(opened.bytes, base.bytes))
		add('Originally opened', opened.file.name, opened.bytes);
	add('Before conflicting edits', base.file.name, base.bytes);
	add('My edits', fileName, mine);
	if (differs(mine, local)) add('Combined before conflict', base.file.name, local);
	add('Cloud version', remote.file.name, remote.bytes);
	return {
		name: `${fileName.replace(/\.[^./\\]+$/u, '')} (recovery).zip`,
		bytes: await writeZipIncremental(null, parts, undefined, {
			extraStore: new Set(parts.keys()),
		}),
	};
}

export interface PartChange {
	name: string;
	change: 'changed' | 'added' | 'removed';
}
export interface ConflictComparison {
	remote: PartChange[];
	local: PartChange[];
	both: PartChange[];
}

/** The package parts each side changed since the last common version. */
export async function compareConflict({
	base,
	local,
	remote,
}: StorageConflict): Promise<ConflictComparison> {
	const { diffOpcPackages } = await import('ooxml-core/opc');
	const changes = async (other: Uint8Array) => {
		const diff = await diffOpcPackages(base.bytes, other);
		return (['changed', 'added', 'removed'] as const).flatMap((change) =>
			diff[change].map((name) => ({ name, change })),
		);
	};
	const [theirs, mine] = await Promise.all([changes(remote.bytes), changes(local)]);
	const names = new Set(mine.map(({ name }) => name));
	return { remote: theirs, local: mine, both: theirs.filter(({ name }) => names.has(name)) };
}
