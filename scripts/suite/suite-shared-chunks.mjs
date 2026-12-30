import { hasChunkName } from './suite-chunks.mjs';

// Each entry starts independently, including workers. Collect its static imports
// and the dynamic imports that can be made once those scripts have loaded.
function loadGraph(chunks) {
	const starts = new Set();
	const lazy = new Set();
	for (const [file, chunk] of chunks) {
		if (chunk.isEntry) starts.add(file);
		for (const target of chunk.dynamicImports) if (chunks.has(target)) lazy.add(target);
	}
	const required = new Map([...chunks.keys()].map((file) => [file, new Set()]));
	const next = new Map();
	for (const root of new Set([...starts, ...lazy])) {
		const requests = new Set();
		const pending = new Set([root]);
		for (const file of pending) {
			const chunk = chunks.get(file);
			required.get(file).add(root);
			for (const child of chunk.imports) if (chunks.has(child)) pending.add(child);
			for (const child of chunk.dynamicImports) if (lazy.has(child)) requests.add(child);
		}
		next.set(root, requests);
	}
	// A plugin may expose a lazy entry without an import path from this page.
	// Its caller is unknown, so give it an independent starting point.
	const reached = new Set(starts);
	for (const root of reached) for (const child of next.get(root)) reached.add(child);
	for (const root of lazy) if (!reached.has(root)) starts.add(root);
	return { starts, lazy, required, next };
}

// A dialog and its editor may use the same helper. When the dialog opens
// exclusively through that editor, the editor has already loaded the helper.
// A second way in, for example from Home, must keep the helper separate.
function firstLoads(graph, file) {
	const pending = new Set(graph.starts);
	const first = [];
	const needs = graph.required.get(file);
	for (const root of pending) {
		if (needs.has(root)) first.push(root);
		else for (const child of graph.next.get(root)) pending.add(child);
	}
	return first.length ? JSON.stringify(first.sort()) : undefined;
}

// Merging both ends of a path through a separate file would create a circular
// import. Check the proposed graph before passing any groups to the bundler.
function cyclicGroups(chunks, groups) {
	const owner = new Map();
	for (const group of groups) for (const file of group) owner.set(file, group);
	const edges = new Map();
	for (const [file, chunk] of chunks) {
		const from = owner.get(file) ?? file;
		if (!edges.has(from)) edges.set(from, new Set());
		for (const dep of chunk.imports) {
			const to = owner.get(dep) ?? dep;
			if (to !== from) edges.get(from).add(to);
		}
	}
	return groups.filter((group) => {
		const pending = new Set(edges.get(group));
		for (const node of pending) {
			if (node === group) return true;
			for (const child of edges.get(node) ?? []) pending.add(child);
		}
		return false;
	});
}

/** Group only helpers fetched together on every route. Derive the groups from
 * the tree-shaken output, as unused re-exports in the sources would make a
 * blank file appear to need entire editors. Leave the entry points separate. */
export function sharedChunkGroups(outputs) {
	const chunks = new Map();
	for (const item of outputs) if (item.type === 'chunk') chunks.set(item.fileName, item);
	const graph = loadGraph(chunks);
	const candidates = new Map();
	for (const [file, chunk] of chunks) {
		if (chunk.isEntry || graph.lazy.has(file) || hasChunkName(chunk)) continue;
		if (!chunk.moduleIds.length || chunk.moduleIds.some((id) => id.startsWith('\0'))) continue;
		const key = firstLoads(graph, file);
		if (!key) continue;
		if (!candidates.has(key)) candidates.set(key, []);
		candidates.get(key).push(file);
	}
	const groups = [...candidates.values()].filter((group) => group.length > 1);
	const cyclic = new Set(cyclicGroups(chunks, groups));
	const names = new Map();
	for (const [index, group] of groups.entries()) {
		if (cyclic.has(group)) continue;
		for (const file of group) {
			for (const id of chunks.get(file).moduleIds) names.set(id, 'shared-' + index);
		}
	}
	return names;
}
