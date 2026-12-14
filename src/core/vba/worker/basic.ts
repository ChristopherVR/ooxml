import { forEachChild, parseModule, type MemberAccess } from 'vba-interpreter/lang';
import { forEachStatement } from 'vba-interpreter/semantic';
import type { VbaRunModule } from '../run/protocol';

type Prepared = VbaRunModule & { readonly basic?: boolean };

export function prepareBasic(modules: readonly VbaRunModule[]): readonly Prepared[] {
	const selected = new Set<string>();
	for (const m of modules)
		if (m.basicLibrary) selected.add((m.basicLibrary + '.' + m.name).toLowerCase());
	return modules.map((m) => {
		const input: Prepared = m.dialect === 'basic' ? { ...m, basic: true } : m;
		return m.basicLibrary ? qualify(input, selected) : input;
	});
}

/** Only adapt qualified names in the worker copy. Basic assignment semantics
 * belong to the interpreter because a Variant's type can change at runtime. */
function qualify(module: Prepared, selected: ReadonlySet<string>): Prepared {
	const { source } = module;
	const parsed = parseModule(source, { moduleKind: 'standard', basic: module.basic === true });
	if (parsed.module.directives.length || parsed.diagnostics.length) return module;
	const globals = new Set<string>();
	for (const m of parsed.module.members) {
		if (m.kind === 'VariableDeclaration' || m.kind === 'ConstDeclaration')
			for (const item of m.declarators) globals.add(item.name.name.toLowerCase());
		else if (m.kind === 'ProcedureDeclaration') globals.add(m.name.name.toLowerCase());
	}
	const edits: { at: number; end: number }[] = [];
	for (const proc of parsed.module.members) {
		if (proc.kind !== 'ProcedureDeclaration') continue;
		const locals = new Set(proc.parameters.map((p) => p.name.name.toLowerCase()));
		forEachStatement(proc.body, (s) => {
			if (s.kind === 'VariableDeclaration' || s.kind === 'ConstDeclaration')
				for (const item of s.declarators) locals.add(item.name.name.toLowerCase());
		});
		// The interpreter binds Module.Procedure, including its visibility.
		// Blank just the selected library prefix to retain all source positions.
		const pending: Parameters<typeof forEachChild>[0][] = [proc];
		while (pending.length) {
			const node = pending.pop()!;
			forEachChild(node, (child) => pending.push(child));
			if (node.kind !== 'MemberAccess') continue;
			const pair = (node as MemberAccess).object;
			if (pair?.kind !== 'MemberAccess' || pair.object?.kind !== 'Name') continue;
			const lib = pair.object.name.name.toLowerCase();
			if (
				locals.has(lib) ||
				globals.has(lib) ||
				!selected.has(lib + '.' + pair.member.name.toLowerCase())
			)
				continue;
			const start = pair.object.span.start;
			const next = pair.member.span.start;
			if (start.line === next.line) edits.push({ at: start.offset, end: next.offset });
		}
	}
	if (!edits.length) return module;
	let from = 0;
	const chunks: string[] = [];
	for (const { at, end } of edits.sort((a, b) => a.at - b.at)) {
		chunks.push(source.slice(from, at), ' '.repeat(end - at));
		from = end;
	}
	chunks.push(source.slice(from));
	return { ...module, source: chunks.join('') };
}
