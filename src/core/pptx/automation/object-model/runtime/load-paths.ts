import { invalid, unsupported } from '../errors';

/** The properties to load below an object; an empty tree stands for all of its plain ones. */
export interface LoadTree {
	[property: string]: LoadTree;
}

const MAX_PATHS = 1_000;
const MAX_DEPTH = 16;

function paths(option: unknown, prefix: string, depth: number): string[] {
	if (depth > MAX_DEPTH) throw invalid('The load options are nested too deeply');
	if (typeof option === 'string')
		return option.split(',').flatMap((path) => (path.trim() ? [prefix + path.trim()] : []));
	if (Array.isArray(option)) {
		if (option.length > MAX_PATHS) throw invalid(`A load names at most ${MAX_PATHS} properties`);
		return option.flatMap((entry) => {
			if (typeof entry !== 'string') throw invalid('Property names to load are strings');
			return paths(entry, prefix, depth + 1);
		});
	}
	if (!option || typeof option !== 'object')
		throw invalid('Name the properties to load as a string, an array or an object');
	return Object.entries(option).flatMap(([name, value]) => {
		if (name === 'select' || name === 'expand') return paths(value, prefix, depth + 1);
		if (name === 'top' || name === 'skip')
			throw unsupported(`The load option "${name}" is not supported`);
		if (value === false || value === undefined) return [];
		if (name === '$all') return [`${prefix}$all`];
		return value === true ? [prefix + name] : paths(value, `${prefix}${name}/`, depth + 1);
	});
}

/** What `load(...)` names: `"a, b/c"`, `["a", "b/c"]` or `{ a: true, b: { c: true } }`. */
export function loadTree(option: unknown): LoadTree {
	const tree: LoadTree = Object.create(null) as LoadTree;
	if (option === undefined) return tree;
	const named = paths(option, '', 0);
	if (named.length > MAX_PATHS) throw invalid(`A load names at most ${MAX_PATHS} properties`);
	for (const path of named) {
		const steps = path.split('/');
		if (steps.length > MAX_DEPTH) throw invalid('A property path is too deep');
		let node = tree;
		for (const step of steps) node = node[step] ??= Object.create(null) as LoadTree;
	}
	return tree;
}
