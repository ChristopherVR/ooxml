/** Lists the files of a connected folder. Loads with the first search that has one. */
import { native, snapshots } from './disk-access.js';

function scanWarning(truncated, skipped, items) {
	const warning = truncated
		? 'Search limit reached. Connect a smaller folder to include remaining files.'
		: '';
	if (!skipped) return warning;
	const skippedWarning =
		skipped === 1
			? `1 inaccessible ${items === 'folders' ? 'folder' : 'folder or file'} was skipped.`
			: `${skipped} inaccessible ${items} were skipped.`;
	return warning ? `${warning} ${skippedWarning}` : skippedWarning;
}
export async function* entries(folder, signal) {
	if (folder.type === 'native') {
		const result = await native('disk_scan', { root: folder.root });
		folder.warning = scanWarning(result.truncated, result.skipped, 'folders or files');
		for (const item of result.files) {
			signal.throwIfAborted();
			yield { ...item, folderId: folder.id };
		}
	} else if (folder.type === 'snapshot') {
		for (const file of snapshots.get(folder.id) || []) {
			signal.throwIfAborted();
			yield {
				name: file.name,
				path: file.webkitRelativePath
					? file.webkitRelativePath.split('/').slice(1).join('/')
					: file.name,
				folderId: folder.id,
				file,
			};
		}
	} else {
		let count = 0,
			skipped = 0,
			visited = 0;
		let truncated = false;
		async function* walk(handle, prefix = '', depth = 0) {
			if (depth > 40) {
				skipped++;
				return;
			}
			try {
				for await (const child of handle.values()) {
					signal.throwIfAborted();
					if (++visited > 20000 || count >= 5000) {
						truncated = true;
						return;
					}
					if (child.kind === 'directory') yield* walk(child, prefix + child.name + '/', depth + 1);
					else {
						count++;
						yield {
							name: child.name,
							path: prefix + child.name,
							folderId: folder.id,
							handle: child,
						};
					}
					if (count % 50 === 0) await new Promise((resolve) => setTimeout(resolve, 0));
				}
			} catch (error) {
				if (signal.aborted || depth === 0 || error?.name === 'NotAllowedError') throw error;
				skipped++;
			}
		}
		yield* walk(folder.handle);
		folder.warning = scanWarning(truncated, skipped, 'folders');
	}
}
