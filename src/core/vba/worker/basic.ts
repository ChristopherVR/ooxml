import {
	forEachChild,
	parseModule,
	type MemberAccess,
	type VariableDeclaration,
} from 'vba-interpreter/lang';
import { forEachStatement } from 'vba-interpreter/semantic';
import { plainBasicSource } from '../run/basic-module';
import type { VbaRunModule } from '../run/protocol';
import { VbaProtocolError } from '../run/wire';
import { DEFAULT_VBA_MODEL_LIMITS } from '../limits';

export function prepareBasic(modules: readonly VbaRunModule[]): readonly VbaRunModule[] {
	const selected = new Set<string>();
	for (const m of modules)
		if (m.basicLibrary) selected.add((m.basicLibrary + '.' + m.name).toLowerCase());
	return modules.map((m) => adapt(m, selected));
}

/** Adapt only parsed references. Neither strings nor comments are executable code. */
function adapt(module: VbaRunModule, selected: ReadonlySet<string>): VbaRunModule {
	const plain = module.dialect === 'basic';
	if (!plain && !module.basicLibrary) return module;
	const source = plain ? plainBasicSource(module.source) : module.source;
	const parsed = parseModule(source, { moduleKind: 'standard' });
	if (parsed.module.directives.length) {
		if (plain) throw new VbaProtocolError('Conditional compilation is unavailable in plain Basic.');
		return module;
	}
	if (parsed.diagnostics.length) return { ...module, source };
	const globals = new Map<string, boolean>();
	const declare = (names: Map<string, boolean>, declaration: VariableDeclaration) => {
		for (const item of declaration.declarators)
			names.set(
				item.name.name.toLowerCase(),
				!item.dimensions && item.asClause?.type.builtin === 'Object' && !item.asClause.isArray,
			);
	};
	for (const member of parsed.module.members)
		if (member.kind === 'VariableDeclaration') declare(globals, member);
	const edits: { at: number; end: number; text: string }[] = [];
	let extra = 0;
	for (const proc of parsed.module.members) {
		if (proc.kind !== 'ProcedureDeclaration') continue;
		const locals = new Map<string, boolean>();
		locals.set(
			proc.name.name.toLowerCase(),
			proc.returnType?.type.builtin === 'Object' && !proc.returnType.isArray,
		);
		for (const p of proc.parameters)
			locals.set(
				p.name.name.toLowerCase(),
				!p.isArray && p.asClause?.type.builtin === 'Object' && !p.asClause.isArray,
			);
		forEachStatement(proc.body, (s) => {
			if (s.kind === 'VariableDeclaration') declare(locals, s);
		});
		if (module.basicLibrary) {
			// The interpreter already binds Module.Procedure, including its visibility.
			// Blank just the selected library prefix and preserve source coordinates.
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
				if (start.line !== next.line) continue;
				edits.push({
					at: start.offset,
					end: next.offset,
					text: ' '.repeat(next.offset - start.offset),
				});
			}
		}
		if (!plain) continue;
		forEachStatement(proc.body, (s) => {
			if (
				s.kind !== 'Assignment' ||
				s.assignment !== 'Let' ||
				s.explicitLet ||
				s.target.kind !== 'Name'
			)
				return;
			const key = s.target.name.name.toLowerCase();
			if (locals.get(key) ?? globals.get(key)) {
				const at = s.target.span.start.offset;
				edits.push({ at, end: at, text: 'Set ' });
				extra += 4;
			}
		});
	}
	if (source.length + extra > DEFAULT_VBA_MODEL_LIMITS.maxModuleChars)
		throw new VbaProtocolError('Basic module exceeds the adapted source limit.');
	let from = 0;
	const chunks: string[] = [];
	for (const { at, end, text } of edits.sort((a, b) => a.at - b.at)) {
		chunks.push(source.slice(from, at), text);
		from = end;
	}
	chunks.push(source.slice(from));
	return { name: module.name, kind: 'standard', source: chunks.join('') };
}
