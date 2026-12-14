import { parseModule, type VariableDeclaration } from 'vba-interpreter/lang';
import { forEachStatement } from 'vba-interpreter/semantic';
import { plainBasicSource } from '../run/basic-module';
import type { VbaRunModule } from '../run/protocol';
import { VbaProtocolError } from '../run/wire';
import { DEFAULT_VBA_MODEL_LIMITS } from '../limits';

/** Basic allows a plain assignment to bind an object variable. Use parsed
 * destinations so strings, comments and property writes stay untouched. */
export function prepareBasic(module: VbaRunModule): VbaRunModule {
	if (module.dialect !== 'basic') return module;
	const source = plainBasicSource(module.source);
	const parsed = parseModule(source, { moduleKind: 'standard' });
	if (parsed.module.directives.length)
		throw new VbaProtocolError('Conditional compilation is unavailable in plain Basic.');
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
	const positions: number[] = [];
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
		forEachStatement(proc.body, (s) => {
			if (
				s.kind !== 'Assignment' ||
				s.assignment !== 'Let' ||
				s.explicitLet ||
				s.target.kind !== 'Name'
			)
				return;
			const key = s.target.name.name.toLowerCase();
			if (locals.get(key) ?? globals.get(key)) positions.push(s.target.span.start.offset);
		});
	}
	if (source.length + positions.length * 4 > DEFAULT_VBA_MODEL_LIMITS.maxModuleChars)
		throw new VbaProtocolError('Basic module exceeds the adapted source limit.');
	let from = 0;
	const chunks: string[] = [];
	for (const at of positions.sort((a, b) => a - b)) {
		chunks.push(source.slice(from, at), 'Set ');
		from = at;
	}
	chunks.push(source.slice(from));
	return { name: module.name, kind: 'standard', source: chunks.join('') };
}
