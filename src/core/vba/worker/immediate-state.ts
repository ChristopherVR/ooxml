import type { VbaProgram } from 'vba-interpreter/exec';
import { parseModule, type Expression, type Argument } from 'vba-interpreter/lang';
import {
	EMPTY,
	NULL,
	vBool,
	vDate,
	vDbl,
	vInt,
	vLng,
	vSng,
	vStr,
	type Value,
} from 'vba-interpreter/runtime';
import type { VbaRunModule } from '../run/protocol';

interface Scalar {
	readonly name: string;
	readonly module: string;
	readonly index: number;
}

export interface ImmediateState {
	readonly module: VbaRunModule;
	readonly access: string;
	readonly variables: readonly Scalar[];
}

const identifier = /^[A-Za-z][A-Za-z0-9_]{0,254}$/u;
const scalarTypes = new Set([
	'Boolean',
	'Byte',
	'Integer',
	'Long',
	'Single',
	'Double',
	'Currency',
	'String',
	'Date',
]);

/**
 * The interpreter retains module variables between public calls but has no evaluate API.
 * Give it one private-to-the-worker module for simple, explicitly typed public scalars.
 * Only parsed, plain identifiers enter the source. Values arrive as runtime arguments.
 * This module never enters the document, project model or list of runnable procedures.
 */
export function immediateState(modules: readonly VbaRunModule[]): ImmediateState | undefined {
	const variables: Scalar[] = [];
	const reserved = new Set<string>();
	for (const module of modules) {
		for (const source of [module.name, module.source]) {
			for (const match of source.matchAll(/OoImmediate\d+/gi)) {
				if (reserved.size >= 1024) return;
				reserved.add(match[0].toLowerCase());
			}
		}
		if (
			module.kind !== 'standard' ||
			!identifier.test(module.name) ||
			!/\b(?:Public|Global)\b/i.test(module.source) ||
			variables.length >= 256
		)
			continue;
		const parsed = parseModule(module.source, {
			moduleKind: module.kind,
			basic: module.dialect === 'basic',
		});
		if (parsed.diagnostics.length || parsed.module.directives.length) continue;
		for (const member of parsed.module.members) {
			if (
				member.kind !== 'VariableDeclaration' ||
				(member.keyword !== 'Public' && member.keyword !== 'Global')
			)
				continue;
			for (const item of member.declarators) {
				const clause = item.asClause;
				if (
					variables.length >= 256 ||
					!clause?.type.builtin ||
					!scalarTypes.has(clause.type.builtin) ||
					clause.isNew ||
					clause.fixedLength ||
					clause.isArray ||
					item.dimensions ||
					item.withEvents ||
					item.name.suffix ||
					item.name.bracketed ||
					!identifier.test(item.name.name)
				)
					continue;
				variables.push({ module: module.name, name: item.name.name, index: variables.length });
			}
		}
	}
	if (!variables.length) return;
	let i = 1;
	while (reserved.has(`ooimmediate${i}`)) i++;
	const name = `OoImmediate${i}`;
	const access = `${name}Access`;
	const lines = [
		'Option Explicit',
		`Public Sub ${access}(ByVal ${name}Index As Long, ByVal ${name}Write As Boolean, ByVal ${name}Value As Variant)`,
		`Select Case ${name}Index`,
	];
	for (const variable of variables) {
		const reference = `${variable.module}.${variable.name}`;
		lines.push(
			`Case ${variable.index}`,
			`If ${name}Write Then`,
			`${reference} = ${name}Value`,
			'Else',
			`Debug.Print ${reference}`,
			'End If',
		);
	}
	lines.push('End Select', 'End Sub', '');
	return {
		module: { name, kind: 'standard', source: lines.join('\r\n') },
		access: `${name}.${access}`,
		variables,
	};
}

/** Only direct literals can be passed to run without evaluating another expression. */
function literal(expr: Expression): Value | undefined {
	switch (expr.kind) {
		case 'StringLiteral':
			return vStr(expr.value);
		case 'BooleanLiteral':
			return vBool(expr.value);
		case 'DateLiteral':
			return vDate(expr.value);
		case 'EmptyLiteral':
			return EMPTY;
		case 'NullLiteral':
			return NULL;
	}
	const sign = expr.kind === 'Unary' && expr.operator === '-' ? -1 : 1;
	const number = expr.kind === 'Unary' && expr.operator !== 'Not' ? expr.operand : expr;
	if (number.kind !== 'NumberLiteral' || number.radix !== 10 || !Number.isFinite(number.value))
		return;
	const value = number.value * sign;
	switch (number.literalType) {
		case 'Integer':
			return vInt(value);
		case 'Long':
			return vLng(value);
		case 'Single':
			return vSng(Math.fround(value));
		case 'Double':
			return vDbl(value);
		default:
			return;
	}
}

interface LiveCall {
	readonly name: string;
	readonly args: readonly Value[];
	readonly print: boolean;
}

/** Recognize a single complete statement. Compound expressions and statements
 * still use the isolated Immediate module. Never call a procedure twice. */
export function liveImmediateCall(
	module: VbaRunModule,
	program: VbaProgram,
	state: ImmediateState | undefined,
): LiveCall | undefined {
	const parsed = parseModule(module.source, { moduleKind: module.kind });
	const proc = parsed.module.members[0];
	if (
		parsed.diagnostics.length ||
		parsed.module.directives.length ||
		parsed.module.members.length !== 1 ||
		proc?.kind !== 'ProcedureDeclaration' ||
		proc.body.length !== 1
	)
		return;
	const statement = proc.body[0]!;
	let target: Expression;
	let args: readonly Argument[] = [];
	let write: Value | undefined;
	let print = false;
	let indexed = false;
	if (statement.kind === 'Print' && statement.channel === 'debug') {
		const item = statement.items[0];
		if (statement.items.length !== 1 || !item?.value || item.form !== 'value' || item.separator)
			return;
		target = item.value;
		print = true;
	} else if (statement.kind === 'Call') {
		target = statement.callee;
		args = statement.args;
	} else if (statement.kind === 'Assignment' && statement.assignment === 'Let') {
		target = statement.target;
		write = literal(statement.value);
		if (!write) return;
	} else return;
	if (target.kind === 'CallOrIndex') {
		if (args.length || write) return;
		indexed = true;
		args = target.args;
		target = target.target;
	}
	const owner =
		target.kind === 'MemberAccess' && target.object?.kind === 'Name'
			? target.object.name
			: undefined;
	const ref =
		target.kind === 'Name'
			? target.name
			: target.kind === 'MemberAccess' && owner
				? target.member
				: undefined;
	if (!ref || ref.suffix || ref.bracketed || owner?.suffix || owner?.bracketed) return;
	const matches = (item: { module: string; name: string }) =>
		(!owner || item.module.toLowerCase() === owner.name.toLowerCase()) &&
		item.name.toLowerCase() === ref.name.toLowerCase();
	const vars = state?.variables.filter(matches) ?? [];
	const procedures = program
		.procedures()
		.filter(
			(p) =>
				p.moduleKind === 'standard' &&
				p.scope === 'Public' &&
				p.module !== state?.module.name &&
				matches(p),
		);
	if (procedures.length + vars.length !== 1) return;
	if (state && vars[0] && (print || write) && !indexed && !args.length)
		return {
			name: state.access,
			args: [vLng(vars[0].index), vBool(!!write), write ?? EMPTY],
			print: false,
		};
	const procedure = procedures[0];
	if (
		write ||
		!procedure ||
		!procedure.canRun ||
		(procedure.kind !== 'Function' && (print || procedure.kind !== 'Sub'))
	)
		return;
	const values: Value[] = [];
	for (const arg of args) {
		if (arg.name || !arg.value || arg.byVal) return;
		const value = literal(arg.value);
		if (!value) return;
		values.push(value);
	}
	return { name: `${procedure.module}.${procedure.name}`, args: values, print };
}
