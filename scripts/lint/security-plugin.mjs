/* oxlint-disable security/no-incomplete-url-scheme-check -- the rule names the scheme it looks for */
/* oxlint-disable security/no-exponential-regexp -- the messages show the shape they report */
/**
 * Oxlint plugin: the patterns code scanning (CodeQL) has flagged in this repository, caught at lint
 * time. Each rule is a syntactic approximation of one CodeQL query; it cannot follow data flow, so
 * it errs towards the shape that produced real alerts here. `scripts/lint/security-lint.mjs` runs it
 * (with eslint-plugin-regexp for polynomial regular expressions) against a baseline that may only
 * shrink; see `docs/project/security-lint.md`.
 */

import {
	adjacentRunsShape,
	exponentialShape,
	leadingTrapShape,
	misleadingAnchorShape,
} from './security-plugin-regexp.mjs';

/** The string a literal or expression-free template literal holds, if any. */
function staticString(node) {
	if (!node) return undefined;
	if (node.type === 'Literal' && typeof node.value === 'string') return node.value;
	if (node.type === 'TemplateLiteral' && node.expressions.length === 0) {
		return node.quasis[0]?.value.cooked ?? undefined;
	}
	return undefined;
}

/** `{ pattern, flags }` of a regular expression literal or `new RegExp('...', '...')`. */
function staticRegExp(node) {
	if (!node) return undefined;
	if (node.type === 'Literal' && node.regex) return node.regex;
	if (
		(node.type === 'NewExpression' || node.type === 'CallExpression') &&
		node.callee.type === 'Identifier' &&
		node.callee.name === 'RegExp'
	) {
		const pattern = staticString(node.arguments[0]);
		if (pattern === undefined) return undefined;
		return { pattern, flags: staticString(node.arguments[1]) ?? '' };
	}
	return undefined;
}

function propertyName(member) {
	if (member?.type !== 'MemberExpression') return undefined;
	return member.computed ? staticString(member.property) : member.property.name;
}

/** The method name of `x.name(...)` or `x?.name(...)`. */
function methodName(call) {
	return call.callee.type === 'MemberExpression' ? propertyName(call.callee) : undefined;
}

/** Module-level `const NAME = 'string'` bindings, so a rule can see through a named constant. */
function moduleStrings(program) {
	const strings = new Map();
	for (const statement of program.body) {
		const declaration =
			statement.type === 'ExportNamedDeclaration' ? statement.declaration : statement;
		if (declaration?.type !== 'VariableDeclaration' || declaration.kind !== 'const') continue;
		for (const declarator of declaration.declarations) {
			const value = staticString(declarator.init);
			if (declarator.id.type === 'Identifier' && value !== undefined) {
				strings.set(declarator.id.name, value);
			}
		}
	}
	return strings;
}

function trackModuleStrings(context) {
	let strings = new Map();
	return {
		Program(node) {
			strings = moduleStrings(node);
		},
		resolve(node) {
			const value = staticString(node);
			if (value !== undefined) return value;
			return node?.type === 'Identifier' ? strings.get(node.name) : undefined;
		},
		context,
	};
}

// A URL or bare host name, the way CodeQL's js/incomplete-url-substring-sanitization recognises one.
const URL_LIKE =
	/^(?:[a-z][a-z\d+.-]*:)?\/\/[a-z\d-]+(?:\.[a-z\d-]+)+(?:[:/?#]|$)|^(?:[a-z\d-]+\.)+(?:com|org|net|io|dev|app|gov|edu|co|uk|de|info|test|example)(?:[:/?#]|$)/i;

// A URL that stops at its host (`https://example.com`, `//example.com:8080`, `example.com`): as a
// prefix it also matches `https://example.com.attacker.example`.
const OPEN_ENDED_HOST = /^(?:(?:[a-z][a-z\d+.-]*:)?\/\/)?[a-z\d-]+(?:\.[a-z\d-]+)+(?::\d+)?$/i;
// A bare host name with no leading dot: as a suffix it also matches `attackerexample.com`.
const BARE_HOST = /^[a-z\d-]+(?:\.[a-z\d-]+)+$/i;

const noUrlSubstringCheck = {
	meta: {
		type: 'problem',
		docs: {
			description:
				'Do not decide on a URL or namespace by searching for it as a substring, or by a prefix or suffix that stops at the host.',
		},
		messages: {
			url: "'{{value}}' can appear anywhere in the text, with any host around it. Parse it (new URL(...).host, or the parsed XML root's namespaceURI) and compare exactly, or skip cheaply on a fragment that is not a URL.",
			prefix:
				"'{{value}}' ends at the host, so '{{value}}.attacker.example' also starts with it. Parse it and compare new URL(...).origin or .host exactly, or end the prefix with '/'.",
			suffix:
				"'{{value}}' has no leading dot, so 'attacker{{value}}' also ends with it. Parse it and compare new URL(...).hostname exactly, or test for '.{{value}}' as well.",
		},
		schema: [],
	},
	create(context) {
		const strings = trackModuleStrings(context);
		return {
			Program: strings.Program,
			CallExpression(node) {
				const name = methodName(node);
				const value = strings.resolve(node.arguments[0]);
				if (value === undefined || !URL_LIKE.test(value)) return;
				if (name === 'includes' || name === 'indexOf' || name === 'lastIndexOf') {
					context.report({ node, messageId: 'url', data: { value } });
				} else if (name === 'startsWith' && OPEN_ENDED_HOST.test(value)) {
					context.report({ node, messageId: 'prefix', data: { value } });
				} else if (name === 'endsWith' && BARE_HOST.test(value)) {
					context.report({ node, messageId: 'suffix', data: { value } });
				}
			},
		};
	},
};

/** A regular expression source as the literal text it matches, if it has no special syntax. */
function literalText(pattern) {
	let out = '';
	for (let i = 0; i < pattern.length; i++) {
		const char = pattern[i];
		if (char === '\\') {
			const next = pattern[i + 1];
			if (next === undefined || /[\w]/.test(next)) return undefined;
			out += next;
			i++;
		} else if ('^$.*+?()[]{}|'.includes(char)) {
			return undefined;
		} else {
			out += char;
		}
	}
	return out;
}

const noIdentityReplacement = {
	meta: {
		type: 'problem',
		docs: { description: 'A replacement must change what it matches.' },
		messages: {
			identity:
				"This replaces '{{value}}' with itself. Escape it (for example '\\\\' with '\\\\\\\\') or remove the call.",
		},
		schema: [],
	},
	create(context) {
		return {
			CallExpression(node) {
				const name = methodName(node);
				if (name !== 'replace' && name !== 'replaceAll') return;
				const replacement = staticString(node.arguments[1]);
				if (replacement === undefined) return;
				const regex = staticRegExp(node.arguments[0]);
				const matched = regex
					? regex.flags.includes('i')
						? undefined
						: literalText(regex.pattern)
					: staticString(node.arguments[0]);
				if (
					matched !== undefined &&
					matched !== '' &&
					matched === replacement.replace(/\$\$/g, '$')
				) {
					context.report({ node, messageId: 'identity', data: { value: matched } });
				}
			},
		};
	},
};

// The characters CodeQL's `js/incomplete-sanitization` treats as meta-characters: a routine that
// escapes or removes one must do it everywhere, not once.
const ESCAPED = new Set([
	'\\',
	"'",
	'"',
	'`',
	'<',
	'>',
	'&',
	'\n',
	'\r',
	'\t',
	'*',
	'|',
	'{',
	'}',
	'[',
	']',
	'%',
	'$',
]);
// Path segments a sanitiser removes; once is not enough (`....//` leaves `../`).
const PATH_SEGMENTS = new Set(['..', '/..', '../', '/../']);
const CONTROL = { n: '\n', r: '\r', t: '\t' };

/** Whether a regular expression source only matches characters an escape routine replaces. */
function escapesOnly(pattern) {
	const text = literalText(pattern) ?? CONTROL[/^\\([nrt])$/.exec(pattern)?.[1]];
	if (text !== undefined)
		return (text.length === 1 && ESCAPED.has(text)) || PATH_SEGMENTS.has(text);
	const set = /^\[((?:\\.|[^\]\\])+)\]$/.exec(pattern)?.[1];
	if (!set || set.startsWith('^')) return false;
	const chars = set.replace(/\\(.)/g, (_, c) => CONTROL[c] ?? c);
	return [...chars].every((c) => ESCAPED.has(c));
}

/** Whether `replace(matched, replacement)` turns white space into white space, which is not escaping. */
function spacing(matched, replacement) {
	return /^\s+$/.test(matched ?? '') && /^\s+$/.test(replacement ?? '');
}

/** The replacements of a chain of `replace` calls that `node` ends or stands in. */
function replaceChain(node) {
	let last = node;
	while (
		last.parent?.type === 'MemberExpression' &&
		last.parent.object === last &&
		/^replace(?:All)?$/.test(propertyName(last.parent) ?? '') &&
		last.parent.parent?.type === 'CallExpression'
	)
		last = last.parent.parent;
	const chain = [];
	const isReplace = (at) =>
		at?.type === 'CallExpression' && /^replace(?:All)?$/.test(methodName(at) ?? '');
	for (let at = last; isReplace(at); at = at.callee.object) chain.push(at);
	return chain;
}

/** What a `replace` call looks for, as text or as the source of a regular expression. */
const searched = (call) =>
	staticString(call.arguments[0]) ?? staticRegExp(call.arguments[0])?.pattern;

/**
 * Whether the call puts a backslash before a character (`'\\$&'`, `'\\"'`) while neither it nor
 * another call of its chain does the same for the backslash itself.
 */
function leavesBackslash(call) {
	const escape = /^\\(?:\$[&1]|(["'`{}[\]|*$%<>]))$/.exec(staticString(call.arguments[1]) ?? '');
	const pattern = searched(call);
	if (!escape || pattern === undefined) return false;
	const text = staticString(call.arguments[0]);
	if (text === undefined && !escapesOnly(pattern.replace(/^\(([^()]*)\)$/, '$1'))) return false;
	if (text !== undefined && !(text.length === 1 && ESCAPED.has(text))) return false;
	// A backslash as text, or written `\\\\` in a pattern.
	return !replaceChain(call).some((other) => /^\\$|\\\\/.test(searched(other) ?? ''));
}

const noIncompleteEscape = {
	meta: {
		type: 'problem',
		docs: {
			description: 'Escape or remove every occurrence of a special character, not the first.',
		},
		messages: {
			first:
				"This replaces only the first '{{value}}'. Use replaceAll, or a regular expression with the g flag.",
			backslash:
				"This puts a backslash before some characters but leaves a backslash of the text alone, so '\\' and what follows it read as another escape (js/incomplete-sanitization). Escape the backslash too: add it to the character class, or replace it first.",
		},
		schema: [],
	},
	create(context) {
		return {
			CallExpression(node) {
				if (/^replace(?:All)?$/.test(methodName(node) ?? '') && leavesBackslash(node))
					context.report({ node, messageId: 'backslash' });
				if (methodName(node) !== 'replace') return;
				const pattern = node.arguments[0];
				const replacement = staticString(node.arguments[1]);
				const text = staticString(pattern);
				if (text !== undefined) {
					if (
						((text.length === 1 && ESCAPED.has(text)) || PATH_SEGMENTS.has(text)) &&
						!spacing(text, replacement)
					) {
						context.report({ node, messageId: 'first', data: { value: JSON.stringify(text) } });
					}
					return;
				}
				const regex = staticRegExp(pattern);
				if (
					regex &&
					!regex.flags.includes('g') &&
					!regex.flags.includes('y') &&
					escapesOnly(regex.pattern) &&
					!spacing(CONTROL[/^\\([nrt])$/.exec(regex.pattern)?.[1]], replacement)
				) {
					context.report({ node, messageId: 'first', data: { value: regex.pattern } });
				}
			},
		};
	},
};

const GLOBAL_TARGETS = new Set(['window', 'self', 'globalThis', 'top', 'parent']);

const noMessageWithoutOriginCheck = {
	meta: {
		type: 'problem',
		docs: { description: 'A window or worker-scope message listener checks who sent the message.' },
		messages: {
			origin:
				'A message handler on the global scope must check event.origin or event.source before acting. For a dedicated worker, check that the event came through its private browser channel.',
		},
		schema: [],
	},
	create(context) {
		const source = context.sourceCode ?? context.getSourceCode();
		const binding = (identifier) => {
			for (let scope = source.getScope(identifier); scope; scope = scope.upper) {
				const variable = scope.set.get(identifier.name);
				if (variable) return variable;
			}
			return undefined;
		};
		const unbound = (identifier) => !binding(identifier)?.defs.length;
		const resolve = (expression, seen = new Set()) => {
			const node = unwrap(expression);
			if (node?.type !== 'Identifier') return node;
			const defs = binding(node)?.defs;
			if (defs?.length !== 1) return node;
			const { node: definition, parent } = defs[0];
			if (seen.has(definition)) return node;
			seen.add(definition);
			if (definition.type === 'FunctionDeclaration') return definition;
			if (definition.type === 'VariableDeclarator' && parent?.kind === 'const') {
				if (definition.id.type === 'Identifier') return resolve(definition.init, seen);
			}
			return node;
		};
		const globalObject = (expression) => {
			const target = resolve(expression);
			return target?.type === 'Identifier' && GLOBAL_TARGETS.has(target.name) && unbound(target);
		};
		const check = (listener, node) => {
			const handler = resolve(listener);
			if (
				handler &&
				(handler.type === 'ArrowFunctionExpression' ||
					handler.type === 'FunctionExpression' ||
					handler.type === 'FunctionDeclaration') &&
				!/\.(?:origin|source)\b|\b(?:origin|source)\b\s*[,}]/.test(source.getText(handler))
			) {
				context.report({ node, messageId: 'origin' });
			}
		};
		return {
			CallExpression(node) {
				if (staticString(node.arguments[0]) !== 'message') return;
				const callee = node.callee;
				const global =
					callee.type === 'Identifier'
						? callee.name === 'addEventListener' && unbound(callee)
						: propertyName(callee) === 'addEventListener' && globalObject(callee.object);
				if (global) check(node.arguments[1], node);
			},
			AssignmentExpression(node) {
				const target = node.left;
				const global =
					target.type === 'MemberExpression' &&
					propertyName(target) === 'onmessage' &&
					globalObject(target.object);
				const bare = target.type === 'Identifier' && target.name === 'onmessage' && unbound(target);
				if (global || bare) check(node.right, node);
			},
		};
	},
};

const noIncompleteUrlSchemeCheck = {
	meta: {
		type: 'problem',
		docs: { description: 'A dangerous-scheme check covers javascript:, vbscript: and data:.' },
		messages: {
			scheme:
				'This checks for javascript: alone. vbscript: and data: URLs run script too: allow-list safe schemes (http, https, mailto) instead, or check all three.',
		},
		schema: [],
	},
	create(context) {
		const report = (node, text) => {
			const lower = text.toLowerCase();
			if (lower.includes('javascript') && !lower.includes('vbscript')) {
				context.report({ node, messageId: 'scheme' });
			}
		};
		return {
			Literal(node) {
				if (node.regex) {
					if (/javascript/i.test(node.regex.pattern) && /:/.test(node.regex.pattern)) {
						report(node, node.regex.pattern);
					}
					return;
				}
				if (typeof node.value !== 'string' || node.value.toLowerCase() !== 'javascript:') return;
				// A comparison or prefix test against the scheme alone.
				const parent = node.parent;
				const compared =
					parent?.type === 'BinaryExpression' ||
					(parent?.type === 'CallExpression' &&
						['startsWith', 'includes', 'indexOf', 'endsWith'].includes(methodName(parent) ?? ''));
				if (compared) report(node, node.value);
			},
		};
	},
};

// A host name with a top-level domain inside a regular expression source.
const HOST_IN_REGEXP =
	/[a-z\d-]+(?:\\?\.[a-z\d-]+)*\\?\.(?:com|org|net|io|dev|app|gov|edu|co|uk|test|example)\b/i;

const noLooseHostRegExp = {
	meta: {
		type: 'problem',
		docs: {
			description: 'A regular expression that checks a host is anchored and escapes its dots.',
		},
		messages: {
			dot: "An unescaped '.' in a host name matches any character, so 'wwwXexample.com' passes. Escape it as '\\\\.'.",
			anchor:
				"This host check is not anchored, so the host can appear anywhere ('evil.test/?good.example.com'). Anchor it with ^ (and $ or a path separator), or parse the URL and compare its host.",
		},
		schema: [],
	},
	create(context) {
		return {
			Literal(node) {
				const pattern = node.regex?.pattern;
				if (!pattern) return;
				const host = HOST_IN_REGEXP.exec(pattern)?.[0];
				if (!host) return;
				if (/[a-z\d-]\.[a-z\d-]/i.test(host.replace(/\\\./g, ''))) {
					context.report({ node, messageId: 'dot' });
					return;
				}
				const parent = node.parent;
				const tested =
					parent?.type === 'MemberExpression' &&
					parent.object === node &&
					propertyName(parent) === 'test';
				if (tested && !pattern.startsWith('^')) context.report({ node, messageId: 'anchor' });
			},
		};
	},
};

/** Whether a computed key is a literal or a number-producing expression. */
function isSafeKey(key) {
	if (key.type === 'Literal') return true;
	if (key.type === 'TemplateLiteral' && key.expressions.length === 0) return true;
	if (key.type === 'UnaryExpression' && (key.operator === '-' || key.operator === '+')) return true;
	if (
		key.type === 'BinaryExpression' &&
		['+', '-', '*', '/', '%', '|', '&', '>>', '<<', '>>>'].includes(key.operator)
	) {
		// `i + 1` and the like; a string concatenation of two names is still a dynamic key.
		return key.operator !== '+' || key.left.type === 'Literal' || key.right.type === 'Literal';
	}
	if (key.type === 'UpdateExpression') return true;
	return false;
}

// Names that hold a number by convention: `grid[i][j]`, `cells[row][col]`.
const INDEX_NAME = /^(?:[a-z]|row|col|column|index|idx|pos|x|y|z)$/i;

/** `x!` and `(x as T)` are the expression `x` to a rule reading the shape of a member chain. */
function unwrap(node) {
	let at = node;
	while (at?.type === 'TSNonNullExpression' || at?.type === 'TSAsExpression') at = at.expression;
	return at;
}

/** The function `node` sits in, if that function is exported from the module. */
function exportedFunction(node) {
	for (let at = node.parent; at; at = at.parent) {
		if (!/Function/.test(at.type)) continue;
		const holder = at.parent?.type === 'VariableDeclarator' ? at.parent.parent : at;
		return holder?.parent?.type === 'ExportNamedDeclaration' ||
			holder?.parent?.type === 'ExportDefaultDeclaration'
			? at
			: undefined;
	}
	return undefined;
}

/**
 * Whether `key` names a parameter of the exported function it is read in. Code scanning treats such
 * a parameter as library input whatever its declared type, so `rows[row][column]` there is no index.
 */
function isLibraryParameter(key) {
	if (key.type !== 'Identifier') return false;
	const fn = exportedFunction(key);
	return !!fn?.params.some((param) => {
		const id = param.type === 'AssignmentPattern' ? param.left : param;
		return id.type === 'Identifier' && id.name === key.name;
	});
}

/** Whether `key` is the counter of an enclosing `for (let i = 0; ...)` loop. */
function isLoopCounter(key) {
	for (let at = key.parent; at; at = at.parent) {
		if (at.type !== 'ForStatement' || at.init?.type !== 'VariableDeclaration') continue;
		if (at.init.declarations.some((d) => d.id.type === 'Identifier' && d.id.name === key.name)) {
			return true;
		}
	}
	return false;
}

function isIndexLike(key) {
	if (key.type === 'Identifier') {
		return (INDEX_NAME.test(key.name) && !isLibraryParameter(key)) || isLoopCounter(key);
	}
	// `pos[0]`, `point.x`: a part of a coordinate.
	if (key.type === 'MemberExpression') {
		return key.computed ? key.property.type === 'Literal' : INDEX_NAME.test(key.property.name);
	}
	return false;
}

function isDynamicMember(node) {
	node = unwrap(node);
	return (
		node?.type === 'MemberExpression' &&
		node.computed &&
		!isSafeKey(node.property) &&
		!isIndexLike(node.property)
	);
}

const noPrototypePollutingAssignment = {
	meta: {
		type: 'problem',
		docs: {
			description:
				"Do not write through two dynamic keys: obj[a][b] = v reaches Object.prototype when a is '__proto__'.",
		},
		messages: {
			nested:
				"A write through two dynamic keys alters Object.prototype when the first is '__proto__' or 'constructor'. Use a Map, an Object.create(null) record, or check the key against an allow-list first.",
			alias:
				"'{{name}}' was read through two dynamic keys, so writing to it alters Object.prototype when the first is '__proto__'. Read it with .at() or a Map, or check the keys first.",
		},
		schema: [],
	},
	create(context) {
		const twoDynamic = (node) => isDynamicMember(node) && isDynamicMember(unwrap(node).object);
		// `const cell = rows[row][column]; cell.p = v` is the same write in two statements. Names are
		// tracked per function, which is close enough for the shape the alerts take.
		const aliases = new Map();
		const scopeOf = (node) => {
			for (let at = node.parent; at; at = at.parent)
				if (/Function|Program/.test(at.type)) return at;
			return undefined;
		};
		const check = (target, node) => {
			if (twoDynamic(target)) {
				context.report({ node, messageId: 'nested' });
				return;
			}
			const object = target?.type === 'MemberExpression' ? unwrap(target.object) : undefined;
			if (object?.type !== 'Identifier') return;
			for (let at = scopeOf(node); at; at = scopeOf(at)) {
				if (!aliases.get(at)?.has(object.name)) continue;
				context.report({ node, messageId: 'alias', data: { name: object.name } });
				return;
			}
		};
		return {
			VariableDeclarator(node) {
				if (node.id.type !== 'Identifier' || !twoDynamic(node.init)) return;
				const scope = scopeOf(node);
				if (!aliases.has(scope)) aliases.set(scope, new Set());
				aliases.get(scope).add(node.id.name);
			},
			AssignmentExpression(node) {
				check(node.left, node);
			},
			UnaryExpression(node) {
				if (node.operator === 'delete') check(node.argument, node);
			},
		};
	},
};

/**
 * Whether `call` writes into its first argument, by the names used here (`ensureXmlChild(parent, ...)`,
 * `this.applyOptionalAttribute(object, ...)`, `Object.assign(target, ...)`): a write one call away,
 * where the alerts were. A bare `map.set(key, value)` stores its arguments and writes to neither.
 */
function writesFirstArgument(call) {
	const name = call.callee.type === 'Identifier' ? call.callee.name : methodName(call);
	if (name === 'assign') return call.callee.object?.name === 'Object';
	return /^(?:ensure|apply|set|write|update|delete|remove|merge)[A-Z]/.test(name ?? '');
}

/** The expressions `node` can evaluate to: both sides of `??` and `||`, both arms of `? :`. */
function valueBranches(node) {
	const at = unwrap(node);
	if (at?.type === 'LogicalExpression') {
		return [...valueBranches(at.left), ...valueBranches(at.right)];
	}
	if (at?.type === 'ConditionalExpression') {
		return [...valueBranches(at.consequent), ...valueBranches(at.alternate)];
	}
	return at ? [at] : [];
}

/** The `for (const [name, ...] of x.entries())` loop around `node` whose key `name` is, if any. */
function entriesLoopOf(node, name) {
	for (let at = node.parent; at; at = at.parent) {
		if (at.type !== 'ForOfStatement' || at.left.type !== 'VariableDeclaration') continue;
		const pattern = at.left.declarations[0]?.id;
		if (pattern?.type !== 'ArrayPattern' || pattern.elements[0]?.name !== name) continue;
		const source = unwrap(at.right);
		// `x.entries()`, not `Object.entries(x)`.
		const entries = source?.type === 'CallExpression' && methodName(source) === 'entries';
		return entries && !source.arguments.length ? at : undefined;
	}
	return undefined;
}

const noEntryKeyedWrite = {
	meta: {
		type: 'problem',
		docs: {
			description:
				'Do not write to an object read with the key of an entries() loop: list[index].p = v.',
		},
		messages: {
			keyed:
				"'{{key}}' comes from entries(), whose keys code scanning follows from library input whatever the collection is, so writing to what [{{key}}] read (here or in the function it is passed to) counts as altering Object.prototype for the key '__proto__' (js/prototype-polluting-assignment). Read a list with .at({{key}}), and keep named records in a Map or check the key with Object.hasOwn first.",
		},
		schema: [],
	},
	create(context) {
		/** `{ key, loop }` when `node` can be `other[key]` with `key` from an entries() loop. */
		const keyedRead = (node) => {
			for (const branch of valueBranches(node)) {
				if (branch.type !== 'MemberExpression' || !branch.computed) continue;
				if (branch.property.type !== 'Identifier') continue;
				const loop = entriesLoopOf(branch, branch.property.name);
				if (loop) return { key: branch.property.name, loop };
			}
			return undefined;
		};
		// Variables holding such a read, by loop: `const object = existing[index] ?? {}`.
		const aliases = new Map();
		const aliasKey = (node) => {
			if (node?.type !== 'Identifier') return undefined;
			for (let at = node.parent; at; at = at.parent) {
				const key = aliases.get(at)?.get(node.name);
				if (key) return key;
			}
			return undefined;
		};
		const check = (value, node) => {
			const key = keyedRead(value)?.key ?? aliasKey(unwrap(value));
			if (key) context.report({ node, messageId: 'keyed', data: { key } });
		};
		const checkTarget = (target, node) => {
			const member = unwrap(target);
			if (member?.type === 'MemberExpression') check(member.object, node);
		};
		return {
			VariableDeclarator(node) {
				if (node.id.type !== 'Identifier') return;
				const read = keyedRead(node.init);
				if (!read) return;
				if (!aliases.has(read.loop)) aliases.set(read.loop, new Map());
				aliases.get(read.loop).set(node.id.name, read.key);
			},
			AssignmentExpression(node) {
				checkTarget(node.left, node);
			},
			UnaryExpression(node) {
				if (node.operator === 'delete') checkTarget(node.argument, node);
			},
			CallExpression(node) {
				if (writesFirstArgument(node)) check(node.arguments[0], node);
			},
		};
	},
};

/**
 * A key loop does not define the schema of an options object. In particular, enumerating a
 * mutable defaults object and copying fields from a public input by that same key is not a fixed
 * allow-list. Flag this narrow shape without requiring whole-program data flow.
 */
const noDynamicOptionCopy = {
	meta: {
		type: 'problem',
		docs: { description: 'Copy known options through explicitly named fields, not dynamic keys.' },
		messages: {
			copy: 'Copy options through explicitly named fields and validate each value; do not mirror dynamic keys from a public input.',
		},
		schema: [],
	},
	create(context) {
		function throughKey(node, name) {
			const member = unwrap(node);
			return member?.type === 'MemberExpression' &&
				member.computed &&
				member.property.type === 'Identifier' &&
				member.property.name === name
				? member
				: undefined;
		}
		return {
			ForOfStatement(loop) {
				const keys = unwrap(loop.right);
				if (
					keys?.type !== 'CallExpression' ||
					methodName(keys) !== 'keys' ||
					keys.callee.object?.type !== 'Identifier' ||
					keys.callee.object.name !== 'Object' ||
					loop.left.type !== 'VariableDeclaration' ||
					loop.left.kind !== 'const' ||
					loop.body.type !== 'BlockStatement'
				)
					return;
				const key = loop.left.declarations[0]?.id;
				if (key?.type !== 'Identifier') return;
				const isPublicRead = (node) => {
					const member = throughKey(node, key.name);
					return !!member && isLibraryParameter(unwrap(member.object));
				};
				const reads = new Set();
				for (const statement of loop.body.body) {
					if (statement.type === 'VariableDeclaration' && statement.kind === 'const') {
						for (const declaration of statement.declarations) {
							if (declaration.id.type === 'Identifier' && isPublicRead(declaration.init)) {
								reads.add(declaration.id.name);
							}
						}
					}
					if (statement.type !== 'ExpressionStatement') continue;
					const write = unwrap(statement.expression);
					if (
						write?.type !== 'AssignmentExpression' ||
						write.operator !== '=' ||
						!throughKey(write.left, key.name)
					)
						continue;
					const value = unwrap(write.right);
					if (isPublicRead(value) || (value.type === 'Identifier' && reads.has(value.name))) {
						context.report({ node: write, messageId: 'copy' });
					}
				}
			},
		};
	},
};

const SECRET_NAME =
	/(?:^|[^a-z])(?:token|secret|nonce|salt|password|passcode|otp|session|csrf|key)(?:$|[^a-z])|(?:Token|Secret|Nonce|Salt|Password|Session|Csrf)/;

/** The name the value of `node` is stored under or returned from, if any. */
function bindingName(node) {
	for (let at = node.parent; at; at = at.parent) {
		if (at.type === 'VariableDeclarator' && at.id.type === 'Identifier') return at.id.name;
		if (at.type === 'Property' && at.key.type === 'Identifier') return at.key.name;
		if (at.type === 'AssignmentExpression') {
			return at.left.type === 'Identifier' ? at.left.name : propertyName(at.left);
		}
		if (
			(at.type === 'FunctionDeclaration' || at.type === 'FunctionExpression') &&
			at.id?.type === 'Identifier'
		) {
			return at.id.name;
		}
		if (at.type === 'ArrowFunctionExpression' && at.parent?.type === 'VariableDeclarator') {
			return at.parent.id.name;
		}
		if (at.type.endsWith('Statement') || at.type === 'Program') return undefined;
	}
	return undefined;
}

const noInsecureRandomness = {
	meta: {
		type: 'problem',
		docs: { description: 'Secrets, tokens and session values come from crypto.getRandomValues.' },
		messages: {
			random:
				"Math.random() is predictable; '{{name}}' looks like a secret or token. Use crypto.getRandomValues or crypto.randomUUID.",
		},
		schema: [],
	},
	create(context) {
		return {
			CallExpression(node) {
				const callee = node.callee;
				if (
					callee.type !== 'MemberExpression' ||
					callee.object.type !== 'Identifier' ||
					callee.object.name !== 'Math' ||
					propertyName(callee) !== 'random'
				) {
					return;
				}
				const name = bindingName(node);
				if (name && SECRET_NAME.test(name)) {
					context.report({ node, messageId: 'random', data: { name } });
				}
			},
		};
	},
};

function isTmpdirCall(node) {
	if (node?.type !== 'CallExpression') return false;
	const callee = node.callee;
	return (
		(callee.type === 'Identifier' && callee.name === 'tmpdir') || propertyName(callee) === 'tmpdir'
	);
}

const noPredictableTempPath = {
	meta: {
		type: 'problem',
		docs: { description: 'Temporary files go in a directory made by mkdtemp.' },
		messages: {
			tmp: 'A fixed name under os.tmpdir() can be pre-created or linked by another user. Create a private directory with mkdtemp(join(tmpdir(), prefix)) and write inside it.',
		},
		schema: [],
	},
	create(context) {
		return {
			CallExpression(node) {
				const name = node.callee.type === 'Identifier' ? node.callee.name : methodName(node);
				if (name !== 'join' && name !== 'resolve') return;
				if (node.arguments.length < 2 || !isTmpdirCall(node.arguments[0])) return;
				// mkdtemp(join(tmpdir(), 'prefix-')) is the safe form.
				const parent = node.parent;
				const callee = parent?.type === 'CallExpression' ? parent.callee : undefined;
				const parentName =
					callee?.type === 'Identifier' ? callee.name : callee ? propertyName(callee) : undefined;
				if (parentName && /^mkdtemp(?:Sync)?$/.test(parentName)) return;
				context.report({ node, messageId: 'tmp' });
			},
		};
	},
};

/**
 * Whether the call is the repeat-until-stable removal idiom: `x = x.replace(...)` in a loop of its
 * own function. A removal that only stands in a loop over a list still runs once for each text.
 */
function repeatsUntilStable(call) {
	const target = call.parent;
	const text = call.callee.object;
	if (
		target?.type !== 'AssignmentExpression' ||
		target.left.type !== 'Identifier' ||
		text.type !== 'Identifier' ||
		text.name !== target.left.name
	)
		return false;
	for (let at = target.parent; at; at = at.parent) {
		if (/^(?:For|While|DoWhile)Statement$/.test(at.type)) return true;
		if (/Function|^For(?:In|Of)Statement$/.test(at.type)) return false;
	}
	return false;
}

/** The regular expression `node` is, also when it is a constant of the module that holds one. */
function knownRegExp(node) {
	if (node?.type !== 'Identifier') return staticRegExp(node);
	for (let scope = node.parent; scope; scope = scope.parent) {
		if (scope.type !== 'BlockStatement' && scope.type !== 'Program') continue;
		const init = constDeclarator(scope.body, node.name)?.init;
		if (init) return staticRegExp(init);
	}
	return undefined;
}

const noRegexMarkupRemoval = {
	meta: {
		type: 'problem',
		docs: { description: 'Do not sanitise markup by deleting regular-expression matches.' },
		messages: {
			markup:
				'Deleting markup with a regular expression is incomplete: what is left can join into a new tag (<scr<script>ipt>) and browsers accept tags no pattern lists. Escape the text, or parse it and keep only what is allowed.',
		},
		schema: [],
	},
	create(context) {
		return {
			CallExpression(node) {
				const name = methodName(node);
				if (name !== 'replace' && name !== 'replaceAll') return;
				if (staticString(node.arguments[1]) !== '') return;
				const regex = knownRegExp(node.arguments[0]);
				if (!regex || repeatsUntilStable(node)) return;
				// What a lookaround asks for stays in the text.
				const pattern = regex.pattern.replace(/\(\?<?[=!][^()]*\)/g, '');
				if (
					/<(?:\/?\??script|!--|\/?\\?\[\^?[<>]|\/?\\w|\/?\[a-z|\/?\.)/i.test(pattern) ||
					pattern.includes('-->')
				) {
					context.report({ node, messageId: 'markup' });
				}
			},
		};
	},
};

// A pattern that opens with an unbounded whitespace run: `\s*`, `\s+`, `[\s:]+`, or a class of
// nothing but white space, written out: `[ \t]*`, `[ \u2002\u2003]+`.
const LEADING_SPACE_RUN =
	/^(?:\\s|\[[^\]]*\\s[^\]]*\]|\[(?:\s|\\[tnrfv]|\\u(?:00[aA]0|1680|20(?:0[0-9aA]|2[89fF]|5[fF])|3000|[fF][eE][fF]{2})|\\x[aA]0)+\]| )(?:[*+]|\{\d+,\})/;

// "Everything after the last slash": `[^/]*$`, `[^:]+$`.
const TRAILING_SEGMENT = /^\[\^(?:\\.|[^\]\\])\][*+]\$$/;

/** Whether `pattern` is a choice as a whole: a `|` outside every group and class. */
function hasTopLevelChoice(pattern) {
	let depth = 0;
	for (const [token] of pattern.matchAll(/\\.|\[(?:\\.|[^\]\\])*\]|[(|)]/gsu)) {
		if (token === '(') depth++;
		else if (token === ')') depth--;
		else if (token === '|' && depth === 0) return true;
	}
	return false;
}

const noUnanchoredTrailingMatch = {
	meta: {
		type: 'problem',
		docs: {
			description:
				'Do not search for an end-anchored pattern that opens with an unbounded whitespace run.',
		},
		messages: {
			quadratic:
				'Unanchored, this pattern is retried from every whitespace character of a long run that does not end in a match, which is quadratic (js/polynomial-redos). Start the pattern with (?<!\\s) so a match can only begin where the run does, trim the text with trimEnd() and test what is left, or anchor the pattern with ^.',
			segment:
				'This pattern is retried from every character before the last separator, which is quadratic (js/polynomial-redos). Slice the text at lastIndexOf() instead.',
		},
		schema: [],
	},
	create(context) {
		const check = (node, regex) => {
			if (!regex || regex.flags.includes('y')) return;
			const { pattern } = regex;
			// Of a choice only one side may end at `$`; one inside a group changes nothing.
			if (pattern.startsWith('^') || hasTopLevelChoice(pattern)) return;
			if (!pattern.endsWith('$') || pattern.endsWith('\\$')) return;
			if (LEADING_SPACE_RUN.test(pattern)) context.report({ node, messageId: 'quadratic' });
			else if (TRAILING_SEGMENT.test(pattern)) context.report({ node, messageId: 'segment' });
		};
		return {
			Literal(node) {
				if (node.regex) check(node, node.regex);
			},
			NewExpression(node) {
				check(node, staticRegExp(node));
			},
			CallExpression(node) {
				check(node, staticRegExp(node));
			},
		};
	},
};

/** Whether `node` is a `postMessage` target origin of `'*'`, as a string or `{ targetOrigin }`. */
function wildcardOrigin(node) {
	if (staticString(node) === '*') return true;
	if (node?.type !== 'ObjectExpression') return false;
	return node.properties.some(
		(property) =>
			property.type === 'Property' &&
			!property.computed &&
			(property.key.name ?? property.key.value) === 'targetOrigin' &&
			staticString(property.value) === '*',
	);
}

const noWildcardPostMessage = {
	meta: {
		type: 'problem',
		docs: { description: "Post a window message to a known origin, not '*'." },
		messages: {
			wildcard:
				"postMessage(..., '*') hands the message to whatever document the window holds when it arrives (js/cross-window-information-leak). Post to the recipient's origin (new URL(url).origin, or location.origin for this site's own pages). Where the recipient is opaque and '*' is the only target, disable this rule on the line with a reason that says what the message holds and why no other page can receive it.",
		},
		schema: [],
	},
	create(context) {
		return {
			CallExpression(node) {
				if (methodName(node) !== 'postMessage' || node.arguments.length < 2) return;
				if (wildcardOrigin(node.arguments[1])) context.report({ node, messageId: 'wildcard' });
			},
		};
	},
};

const noAdjacentOverlappingRuns = {
	meta: {
		type: 'problem',
		docs: {
			description:
				'Do not put two unbounded runs of the same character next to each other (js/polynomial-redos).',
		},
		messages: {
			runs: "In {{runs}} the two unbounded runs can match the same character with only optional text between them, so a long run of it is split between them in every possible way before a match fails: quadratic (js/polynomial-redos). Make the second run part of the optional piece ('\\d+(?:\\.\\d*)?', not '\\d+\\.?\\d*'), or drop the redundant run ('\\d+', not '\\d*\\d+').",
			trap: "The optional group {{group}} near the start of an unanchored pattern opens with an unbounded run that something required must follow, so from every character of a long run the run takes the rest of it before the group fails: quadratic over a search (js/polynomial-redos). Keep the run out of the optional piece ('\\d+(?:\\.\\d+)?|\\.\\d+', not '(?:\\d*\\.)?\\d+'), or anchor the pattern.",
		},
		schema: [],
	},
	create(context) {
		const check = (node, regex) => {
			if (!regex) return;
			const shape = adjacentRunsShape(regex.pattern, regex.flags);
			if (shape) {
				context.report({ node, messageId: 'runs', data: { runs: shape.runs } });
				return;
			}
			const trap = leadingTrapShape(regex.pattern, regex.flags);
			if (trap) context.report({ node, messageId: 'trap', data: { group: trap.group } });
		};
		return {
			Literal(node) {
				if (node.regex) check(node, node.regex);
			},
			NewExpression(node) {
				check(node, staticRegExp(node));
			},
			CallExpression(node) {
				check(node, staticRegExp(node));
			},
		};
	},
};

/** Whether `node` is only asked whether it is truthy: `if (x)`, `!x`, `x && y`, `x ? a : b`. */
function isCondition(node) {
	const { parent } = node;
	return (
		(parent?.type === 'UnaryExpression' && parent.operator === '!') ||
		(['IfStatement', 'ConditionalExpression', 'WhileStatement'].includes(parent?.type) &&
			parent.test === node) ||
		(parent?.type === 'LogicalExpression' && parent.left === node && parent.operator === '&&')
	);
}

const noMisleadingRegExpAnchor = {
	meta: {
		type: 'problem',
		docs: {
			description: "Group the alternatives an anchor is meant for: '^(?:a|b)', not '^a|b'.",
		},
		messages: {
			start:
				"Only '{{alternative}}' is anchored at the start; the other alternatives match anywhere (js/regex/missing-regexp-anchor). Group them behind the anchor ('^(?:a|b)', not '^a|b'), or, when that is what is meant, group the anchored one ('^(?:a)|b').",
			end: "Only '{{alternative}}' is anchored at the end; the other alternatives match anywhere (js/regex/missing-regexp-anchor). Group them before the anchor ('(?:a|b)$', not 'a|b$'), or, when that is what is meant, group the anchored one ('a|(?:b)$').",
		},
		schema: [],
	},
	create(context) {
		// A pattern used to replace or capture says what it takes out, so either side may be loose;
		// code scanning exempts the same uses. By name for a pattern kept in a constant.
		const takesOut = (use) => {
			const call = use.parent;
			if (call?.type === 'CallExpression' && call.arguments[0] === use) {
				const name = methodName(call);
				return (
					/^replace(?:All)?$/.test(name ?? '') || (/^match/.test(name ?? '') && !isCondition(call))
				);
			}
			const exec = call?.type === 'MemberExpression' && propertyName(call) === 'exec';
			return exec && call.parent.type === 'CallExpression' && !isCondition(call.parent);
		};
		const found = [];
		const extracted = new Set();
		const check = (node, regex) => {
			if (!regex || takesOut(node)) return;
			const shape = misleadingAnchorShape(regex.pattern);
			if (!shape) return;
			const holder = node.parent?.type === 'VariableDeclarator' ? node.parent.id.name : undefined;
			found.push({ node, holder, shape });
		};
		return {
			Literal(node) {
				if (node.regex) check(node, node.regex);
			},
			NewExpression(node) {
				check(node, staticRegExp(node));
			},
			CallExpression(node) {
				check(node, staticRegExp(node));
			},
			Identifier(node) {
				if (takesOut(node)) extracted.add(node.name);
			},
			'Program:exit'() {
				for (const { node, holder, shape } of found) {
					if (holder && extracted.has(holder)) continue;
					context.report({
						node,
						messageId: shape.side,
						data: { alternative: shape.alternative },
					});
				}
			},
		};
	},
};

const noExponentialRegExp = {
	meta: {
		type: 'problem',
		docs: {
			description:
				'Do not repeat a group that can match the same text in more than one way (js/redos).',
		},
		messages: {
			nested:
				"The repeated group {{group}} holds nothing but another unbounded repetition, so a failing match backtracks through every way of splitting the text between them: exponential (js/redos). Repeat the inner part once ('a+', not '(a+)+'), or make each iteration start with something the repetition cannot match.",
			overlap:
				'Two alternatives of the repeated group {{group}} can match the same character, so a failing match tries every way of choosing between them: exponential (js/redos). Merge them into one character class, or make the alternatives disjoint.',
		},
		schema: [],
	},
	create(context) {
		const check = (node, pattern, flags) => {
			if (pattern === undefined) return;
			const shape = exponentialShape(pattern, flags);
			if (shape) context.report({ node, messageId: shape.reason, data: { group: shape.group } });
		};
		/** The flags of `new RegExp(node, flags)` when `node` is its pattern argument. */
		const constructorFlags = (node) => {
			const call = node.parent;
			if (
				(call?.type === 'NewExpression' || call?.type === 'CallExpression') &&
				call.callee.type === 'Identifier' &&
				call.callee.name === 'RegExp' &&
				call.arguments[0] === node
			) {
				return staticString(call.arguments[1]) ?? '';
			}
			return '';
		};
		return {
			// Regular expression literals, and every string literal: a pattern string reaches
			// `new RegExp` through calls a syntactic rule cannot follow (a search option, a table).
			Literal(node) {
				if (node.regex) check(node, node.regex.pattern, node.regex.flags);
				else if (typeof node.value === 'string') check(node, node.value, constructorFlags(node));
			},
			TemplateLiteral(node) {
				const tagged = node.parent?.type === 'TaggedTemplateExpression' ? node.parent : undefined;
				if (!tagged) return check(node, staticString(node), constructorFlags(node));
				// String.raw`...` is the usual way to write a pattern; its text is the raw source.
				const tag = tagged.tag;
				if (
					node.expressions.length === 0 &&
					tag.type === 'MemberExpression' &&
					tag.object.type === 'Identifier' &&
					tag.object.name === 'String' &&
					propertyName(tag) === 'raw'
				) {
					check(node, node.quasis[0]?.value.raw, constructorFlags(tagged));
				}
			},
		};
	},
};

const FS_CHECKS = new Set(['existsSync', 'statSync', 'lstatSync', 'accessSync']);
const FS_PROMISE_CHECKS = new Set(['exists', 'stat', 'lstat', 'access']);
const FS_ALL_CHECKS = new Set([...FS_CHECKS, ...FS_PROMISE_CHECKS]);
const FS_USES = new Set(
	[
		'readFile',
		'writeFile',
		'appendFile',
		'unlink',
		'open',
		'rm',
		'rename',
		'copyFile',
		'truncate',
		'createReadStream',
		'createWriteStream',
	].flatMap((name) => [name, `${name}Sync`]),
);

/** Whether `node` is the `fs`, `fsp`, `promises` or `fs.promises` object of a method call. */
function isFsObject(node) {
	if (node?.type === 'Identifier') return /^(?:fs|fsp|fsPromises|promises)$/u.test(node.name);
	return node?.type === 'MemberExpression' && propertyName(node) === 'promises';
}

/** The called file-system function of `call`: a bare imported name, or a method of an fs object. */
function fsCallName(call, bareNames, methodNames) {
	const callee = call.callee;
	if (callee.type === 'Identifier') return bareNames.has(callee.name) ? callee.name : undefined;
	if (callee.type !== 'MemberExpression' || !isFsObject(callee.object)) return undefined;
	const name = propertyName(callee);
	return name !== undefined && methodNames.has(name) ? name : undefined;
}

/**
 * Whether `node` is text of the command line: `process.argv[2]`, a `const` that holds or takes it
 * apart, or either side of `??`, `||`, `?:` or `+` around one.
 */
function isCommandLineText(node, depth = 0) {
	const value = unwrap(node);
	if (!value || depth > 6) return false;
	switch (value.type) {
		case 'MemberExpression':
			return (
				(value.object.type === 'Identifier' &&
					value.object.name === 'process' &&
					propertyName(value) === 'argv') ||
				isCommandLineText(value.object, depth)
			);
		case 'CallExpression':
			return (
				value.callee.type === 'MemberExpression' && isCommandLineText(value.callee.object, depth)
			);
		case 'LogicalExpression':
		case 'BinaryExpression':
			return isCommandLineText(value.left, depth) || isCommandLineText(value.right, depth);
		case 'ConditionalExpression':
			return (
				isCommandLineText(value.consequent, depth) || isCommandLineText(value.alternate, depth)
			);
		case 'TemplateLiteral':
			return value.expressions.some((expression) => isCommandLineText(expression, depth));
		case 'Identifier':
			break;
		default:
			return false;
	}
	for (let scope = value.parent; scope; scope = scope.parent) {
		if (FUNCTION_TYPES.has(scope.type)) {
			if (scope.params.some((param) => bindsName(param, value.name))) return false;
		} else if (scope.type === 'BlockStatement' || scope.type === 'Program') {
			const declarator =
				constDeclarator(scope.body, value.name) ?? destructuredFrom(scope.body, value.name);
			if (declarator) return isCommandLineText(declarator.init, depth + 1);
		}
	}
	return false;
}

const noCommandLineRegExp = {
	meta: {
		type: 'problem',
		docs: { description: 'Do not build a regular expression from the command line.' },
		messages: {
			argv: 'This builds a regular expression from a command-line argument (js/regex-injection): a name with a dot or a bracket in it matches the wrong thing, and a pattern can run for ever. Compare the text (includes, ===), or escape it first.',
		},
		schema: [],
	},
	create(context) {
		const check = (node) => {
			if (node.callee.type !== 'Identifier' || node.callee.name !== 'RegExp') return;
			if (isCommandLineText(node.arguments[0])) context.report({ node, messageId: 'argv' });
		};
		return { NewExpression: check, CallExpression: check };
	},
};

const noFsCheckThenUse = {
	meta: {
		type: 'problem',
		docs: {
			description: 'Do not test a path with existsSync/stat/access and then use the same path.',
		},
		messages: {
			race: "{{use}}({{path}}) follows a check of the same path ({{check}} on line {{line}}), so the file can change in between (js/file-system-race). Do the operation and handle the error (an ENOENT catch, the 'wx' flag, or a write to a temporary file followed by a rename).",
		},
		schema: [],
	},
	create(context) {
		const source = context.sourceCode ?? context.getSourceCode();
		/** One frame per enclosing function: the path checks seen so far, by path text. */
		const frames = [{ checks: new Map() }];
		const enter = () => frames.push({ checks: new Map() });
		const leave = () => frames.pop();
		return {
			FunctionDeclaration: enter,
			'FunctionDeclaration:exit': leave,
			FunctionExpression: enter,
			'FunctionExpression:exit': leave,
			ArrowFunctionExpression: enter,
			'ArrowFunctionExpression:exit': leave,
			CallExpression(node) {
				const arg = node.arguments[0];
				if (!arg || arg.type === 'Literal' || arg.type === 'ObjectExpression') return;
				const frame = frames[frames.length - 1];
				const text = source.getText(arg);
				const check = fsCallName(node, FS_CHECKS, FS_ALL_CHECKS);
				if (check) {
					if (!frame.checks.has(text)) frame.checks.set(text, { check, node });
					return;
				}
				const use = fsCallName(node, FS_USES, FS_USES);
				const earlier = use ? frame.checks.get(text) : undefined;
				if (use && earlier && earlier.node.range[0] < node.range[0]) {
					context.report({
						node,
						messageId: 'race',
						data: {
							use,
							path: text,
							check: earlier.check,
							line: String(earlier.node.loc.start.line),
						},
					});
				}
			},
		};
	},
};

// Only enabled in the collaboration media bridge. Linked media stays a link for each viewer.
const noRemoteMediaFetch = {
	meta: {
		type: 'problem',
		docs: { description: 'Room media may read only local object URLs.' },
		messages: {
			remote:
				'Do not fetch a document address to share media (js/file-access-to-http). Resolve the object locally or construct a blob: URL from the page origin and a validated object ID.',
		},
		schema: [],
	},
	create(context) {
		return {
			CallExpression(node) {
				if (node.callee.name !== 'fetch' && methodName(node) !== 'fetch') return;
				const address = node.arguments[0];
				const prefix =
					address?.type === 'TemplateLiteral'
						? address.quasis[0].value.cooked
						: staticString(address);
				if (!prefix?.startsWith('blob:')) context.report({ node, messageId: 'remote' });
			},
		};
	},
};

/** Document model fields that hold the URL of a picture, clip or model a surface draws. */
const RESOURCE_FIELDS = new Set([
	'imageData',
	'svgData',
	'originalPictureData',
	'posterImage',
	'posterFrameData',
	'previewImageData',
	'backgroundImage',
	'mediaData',
	'modelData',
]);
/** Element properties and attributes that make the browser load the URL they are given. */
const LOADING_ATTRIBUTES = new Set(['src', 'poster', 'srcset', 'srcSet']);

/** The values `node` may evaluate to without a call in between: a call is where a guard sits. */
function passedThrough(node) {
	if (!node) return [];
	switch (node.type) {
		case 'TSAsExpression':
		case 'TSNonNullExpression':
		case 'TSSatisfiesExpression':
		case 'ParenthesizedExpression':
		case 'ChainExpression':
			return passedThrough(node.expression);
		case 'LogicalExpression':
			return [...passedThrough(node.left), ...passedThrough(node.right)];
		case 'ConditionalExpression':
			return [...passedThrough(node.consequent), ...passedThrough(node.alternate)];
		default:
			return [node];
	}
}

/** The resource field `node` reads straight from the model, if it does. */
function modelResourceRead(node) {
	for (const value of passedThrough(node)) {
		if (value.type !== 'MemberExpression' || value.computed) continue;
		const name = value.property.name;
		if (RESOURCE_FIELDS.has(name)) return name;
	}
	return undefined;
}

const noUncheckedResourceSrc = {
	meta: {
		type: 'problem',
		docs: {
			description: 'A model resource URL reaches src or poster only through a scheme allow-list.',
		},
		messages: {
			unchecked:
				'{{field}} comes from the document (a deck, a JSON import or a collaborator), so it can hold a script scheme, a data: URL of another type or a scheme-relative //host address that skips the linked-content consent (js/xss-through-dom). Pass it through the shared check first: safeImageSrc / safeMediaSrc / captionTrackSrc from ooxml-ui/pptx (render/resource-src), or getImageSrc, which uses it.',
		},
		schema: [],
	},
	create(context) {
		const check = (node, value) => {
			const field = modelResourceRead(value);
			if (field) context.report({ node, messageId: 'unchecked', data: { field } });
		};
		return {
			JSXAttribute(node) {
				if (
					node.name.type === 'JSXIdentifier' &&
					LOADING_ATTRIBUTES.has(node.name.name) &&
					node.value?.type === 'JSXExpressionContainer'
				)
					check(node, node.value.expression);
			},
			AssignmentExpression(node) {
				if (
					node.left.type === 'MemberExpression' &&
					!node.left.computed &&
					LOADING_ATTRIBUTES.has(node.left.property.name)
				)
					check(node, node.right);
			},
			CallExpression(node) {
				if (methodName(node) !== 'setAttribute' || node.arguments.length < 2) return;
				if (LOADING_ATTRIBUTES.has(staticString(node.arguments[0]))) check(node, node.arguments[1]);
			},
		};
	},
};

/** Whether a template literal builds markup: one of its text parts opens or closes an element. */
function isMarkupTemplate(node) {
	return node.quasis.some((quasi) => /<\/?[a-zA-Z]/u.test(quasi.value.cooked ?? ''));
}

const FUNCTION_TYPES = new Set([
	'FunctionDeclaration',
	'FunctionExpression',
	'ArrowFunctionExpression',
]);

/** Whether `pattern` (a parameter, or part of a destructured one) binds `name`. */
function bindsName(pattern, name) {
	if (!pattern) return false;
	switch (pattern.type) {
		case 'Identifier':
			return pattern.name === name;
		case 'AssignmentPattern':
			return bindsName(pattern.left, name);
		case 'RestElement':
			return bindsName(pattern.argument, name);
		case 'TSParameterProperty':
			return bindsName(pattern.parameter, name);
		case 'ObjectPattern':
			return pattern.properties.some((p) => bindsName(p.type === 'Property' ? p.value : p, name));
		case 'ArrayPattern':
			return pattern.elements.some((element) => bindsName(element, name));
		default:
			return false;
	}
}

/** Whether `fn` is exported: `export function f`, `export const f = () =>`, `export default`. */
function isExported(fn) {
	let node = fn.parent;
	if (node?.type === 'VariableDeclarator') node = node.parent?.parent;
	return node?.type === 'ExportNamedDeclaration' || node?.type === 'ExportDefaultDeclaration';
}

/** The `const` declarator of `name` among a block's own statements, if any. */
function constDeclarator(body, name) {
	for (const statement of body) {
		const declaration =
			statement.type === 'ExportNamedDeclaration' ? statement.declaration : statement;
		if (declaration?.type !== 'VariableDeclaration' || declaration.kind !== 'const') continue;
		for (const declarator of declaration.declarations) {
			if (declarator.id.type === 'Identifier' && declarator.id.name === name) return declarator;
		}
	}
	return undefined;
}

/** The `const { name } = value` or `const [name] = value` declarator of `name` among a block's own statements, if any. */
function destructuredFrom(body, name) {
	for (const statement of body) {
		if (statement.type !== 'VariableDeclaration' || statement.kind !== 'const') continue;
		for (const declarator of statement.declarations)
			if (declarator.id.type !== 'Identifier' && bindsName(declarator.id, name)) return declarator;
	}
	return undefined;
}

/**
 * Whether `node`, written into markup, is a function's parameter passed through unchanged: the
 * parameter itself, a property of it, a `const` holding one, or either side of `??`, `||`, `?:`
 * or `+` around one. A call (an escape or a number conversion), arithmetic and literals end it.
 */
function passesParameterThrough(node, anyFunction = false, depth = 0) {
	if (!node || depth > 6) return false;
	switch (node.type) {
		case 'TSAsExpression':
		case 'TSNonNullExpression':
		case 'TSSatisfiesExpression':
		case 'ChainExpression':
			return passesParameterThrough(node.expression, anyFunction, depth);
		case 'MemberExpression':
			return passesParameterThrough(node.object, anyFunction, depth);
		case 'LogicalExpression':
			return (
				passesParameterThrough(node.left, anyFunction, depth) ||
				passesParameterThrough(node.right, anyFunction, depth)
			);
		case 'ConditionalExpression':
			return (
				passesParameterThrough(node.consequent, anyFunction, depth) ||
				passesParameterThrough(node.alternate, anyFunction, depth)
			);
		case 'BinaryExpression':
			return (
				node.operator === '+' &&
				(passesParameterThrough(node.left, anyFunction, depth) ||
					passesParameterThrough(node.right, anyFunction, depth))
			);
		case 'Identifier':
			break;
		default:
			return false;
	}
	for (let scope = node.parent; scope; scope = scope.parent) {
		if (FUNCTION_TYPES.has(scope.type)) {
			// A library input: a parameter of a function the module exports (code scanning's
			// source). An inner function's parameter is the module's own value.
			if (scope.params.some((param) => bindsName(param, node.name)))
				return anyFunction || isExported(scope);
		} else if (scope.type === 'BlockStatement' || scope.type === 'Program') {
			const declarator =
				constDeclarator(scope.body, node.name) ?? destructuredFrom(scope.body, node.name);
			if (declarator) return passesParameterThrough(declarator.init, anyFunction, depth + 1);
		}
	}
	return false;
}

const noRawMarkupAttribute = {
	meta: {
		type: 'problem',
		docs: {
			description:
				'A parameter written into a markup attribute goes through an escape or a number conversion.',
		},
		messages: {
			raw: "A parameter reaches this markup attribute unchanged, so a caller (a JSON import, a collaborator's edit, a host) can close the attribute and add markup (js/html-constructed-from-input). Convert it where it is written: escapeXmlAttr for text, finiteNumberText (units/finite) for a number.",
		},
		schema: [
			{
				type: 'object',
				properties: { everyFunction: { type: 'boolean' } },
				additionalProperties: false,
			},
		],
	},
	create(context) {
		// Where a module draws a model nobody checked (an imported JSON deck), a parameter of any
		// function can hold text under a number's name, not only one of an exported function.
		const everyFunction = context.options?.[0]?.everyFunction === true;
		return {
			TemplateLiteral(node) {
				if (node.parent?.type === 'TaggedTemplateExpression' || !isMarkupTemplate(node)) return;
				let text = '';
				node.expressions.forEach((expression, index) => {
					text += node.quasis[index]?.value.cooked ?? '';
					if (openAttributeQuote(text) && passesParameterThrough(expression, everyFunction))
						context.report({ node: expression, messageId: 'raw' });
				});
			},
		};
	},
};

/** `el.dataset.x` or `el.getAttribute(...)`, through a cast, `??`, `||` or `!`. */
function readsDomAttribute(node) {
	switch (node?.type) {
		case 'TSAsExpression':
		case 'TSNonNullExpression':
		case 'ChainExpression':
		case 'ParenthesizedExpression':
			return readsDomAttribute(node.expression);
		case 'LogicalExpression':
			return readsDomAttribute(node.left) || readsDomAttribute(node.right);
		case 'MemberExpression':
			return propertyName(node.object) === 'dataset';
		case 'CallExpression':
			return methodName(node) === 'getAttribute';
		default:
			return false;
	}
}

const isFunction = (node) =>
	node?.type === 'ArrowFunctionExpression' || node?.type === 'FunctionExpression';

const noUncheckedPastedJson = {
	meta: {
		type: 'problem',
		docs: {
			description:
				"JSON in a pasted element's attribute is checked field by field before it becomes editor attributes.",
		},
		messages: {
			raw: 'A pasted page can put any JSON in this attribute, and the editor draws it into CSS and saves it (js/xss-through-dom). Rebuild it from what each field may hold: pass the attribute to a reader such as runPropertiesFromData, or the parsed value straight to a checking function.',
		},
		schema: [],
	},
	create(context) {
		return {
			CallExpression(node) {
				if (methodName(node) !== 'parse' || node.callee.object.name !== 'JSON') return;
				if (!readsDomAttribute(node.arguments[0])) return;
				// Handed straight to a function that checks it.
				if (node.parent?.type === 'CallExpression' && node.parent.arguments.includes(node)) return;
				for (let at = node.parent; at; at = at.parent)
					if (isFunction(at) && at.parent?.type === 'Property' && at.parent.key.name === 'getAttrs')
						return context.report({ node, messageId: 'raw' });
			},
		};
	},
};

const noUnguardedDomSpec = {
	meta: {
		type: 'problem',
		docs: {
			description: 'ProseMirror is given the attributes when a DOM spec is drawn by hand.',
		},
		messages: {
			raw: "Without the node's or mark's attributes as its fourth argument, renderSpec draws an array that a collaborator put among them as an element. Draw the spec with renderDomSpec (ooxml-ui docx/render-dom-spec) or a DOMSerializer's serializeNode.",
		},
		schema: [],
	},
	create(context) {
		return {
			CallExpression(node) {
				if (
					methodName(node) === 'renderSpec' &&
					node.callee.object.name === 'DOMSerializer' &&
					node.arguments.length < 4
				)
					context.report({ node, messageId: 'raw' });
			},
		};
	},
};

/** Fields of the presentation model that name the part their content is kept in. */
const PART_FIELD =
	'(?:imagePath|mediaPath|modelPath|posterFramePath|soundPath|svgPath|inkPartPath|colorStylePartPath)';
const PART_CHECK = /\bmedia\.use\(|\b(?:canWriteXmlPart|partRelatesTo)\(/;

const noUncheckedPartWrite = {
	meta: {
		type: 'problem',
		docs: { description: 'A part name in the model is checked before it is written.' },
		messages: {
			unchecked:
				'This part name comes from the model, which another person or a host can fill in: it can name any part of the package. Ask saveSession.media.use (media), canWriteXmlPart (XML of its own kind) or partRelatesTo (a part the source names itself) first, and write a new part otherwise.',
		},
		schema: [],
	},
	create(context) {
		const { sourceCode } = context;
		const field = new RegExp(`\\.${PART_FIELD}$`);
		return {
			CallExpression(node) {
				if (methodName(node) !== 'file' || node.arguments.length < 2) return;
				if (!/(?:^|\.)zip$/i.test(sourceCode.getText(node.callee.object))) return;
				let enclosing = node.parent;
				while (enclosing && !isFunction(enclosing)) enclosing = enclosing.parent;
				const code = sourceCode.getText(enclosing ?? undefined);
				if (PART_CHECK.test(code)) return;
				const path = unwrap(node.arguments[0]);
				const named =
					path.type === 'Identifier'
						? new RegExp(
								`\\b${path.name.replace(/[\\$]/g, '\\$&')}\\s*(?:\\?\\?|\\|\\|)?=\\s*[\\w.?!]*\\.${PART_FIELD}\\b`,
							).test(code)
						: field.test(sourceCode.getText(path));
				if (named) context.report({ node, messageId: 'unchecked' });
			},
		};
	},
};

/** Text that ends with a `url(` or the opening quote of its address. */
const OPENS_CSS_URL = /\burl\(\s*["']?$/iu;
const QUOTE_NAME = /^(?:q|quote|\w+Quote)$/u;

/** A string built from parts, as its static texts and the nodes between them. */
function partsOf(node) {
	const part = unwrap(node);
	const text = staticString(part);
	if (text !== undefined) return [text];
	if (part?.type === 'BinaryExpression' && part.operator === '+') {
		return [...partsOf(part.left), ...partsOf(part.right)];
	}
	if (part?.type === 'TemplateLiteral') {
		return part.quasis.flatMap(({ value }, index) => [
			value.cooked ?? '',
			...(index < part.expressions.length ? partsOf(part.expressions[index]) : []),
		]);
	}
	return part ? [part] : [];
}

/** What `text` holds behind its last `url(` when the address goes on after it. */
function openAddress(text) {
	const start = text.toLowerCase().lastIndexOf('url(');
	// `new URL(` in generated code is no CSS.
	if (start < 0 || /(?:[\w-]|new\s)$/u.test(text.slice(0, start))) return undefined;
	const address = text.slice(start + 4).trimStart();
	const quote = /^["']/u.exec(address)?.[0];
	return address.includes(quote ?? ')', quote ? 1 : 0) ? undefined : address;
}

const SEARCHES = /^(?:startsWith|endsWith|includes|indexOf|lastIndexOf|split)$/u;

/** Whether the text `node` is only looked for in another one, or measured. */
function isSearched(node) {
	const { parent } = node;
	if (parent.type === 'CallExpression') {
		return parent.arguments.includes(node) && SEARCHES.test(methodName(parent) ?? '');
	}
	if (parent.type === 'MemberExpression') return propertyName(parent) === 'length';
	return parent.type === 'BinaryExpression' && /^[!=]==?$/u.test(parent.operator);
}

const noRawCssUrl = {
	meta: {
		type: 'problem',
		docs: { description: 'A CSS url() is built by the function that checks its address.' },
		messages: {
			raw: 'An address written into url() as it is can end the url() and go on with CSS of its own. Build it with cssPictureUrl (a picture of the document), quotedCssUrl (an address already checked) or cssDrawingUrl (a drawing of our own), all from ooxml-core/opc.',
		},
		schema: [],
	},
	create(context) {
		/** Whether `node` is a part of a longer string that is looked at as a whole. */
		const isPart = (node) => {
			let { parent } = node;
			while (parent.type === 'TSNonNullExpression' || parent.type === 'TSAsExpression') {
				parent = parent.parent;
			}
			return (
				(parent.type === 'BinaryExpression' && parent.operator === '+') ||
				(parent.type === 'TemplateLiteral' && node.type !== 'TemplateElement')
			);
		};
		const check = (node) => {
			if (isPart(node)) return;
			const parts = partsOf(node);
			let text = '';
			parts.forEach((part, index) => {
				if (typeof part === 'string') {
					text += part;
					return;
				}
				const address = openAddress(text);
				// Something stands here, whatever it is.
				text += '\u0001';
				if (address === undefined || address.startsWith('#') || /^["']#/u.test(address)) return;
				const next = parts[index + 1];
				const isQuote =
					address === '' &&
					part.type === 'Identifier' &&
					QUOTE_NAME.test(part.name) &&
					typeof next === 'string' &&
					next.startsWith('#');
				if (isQuote) {
					text = `${text.slice(0, -1)}"`;
					return;
				}
				context.report({ node: part, messageId: 'raw' });
			});
			// The address is put behind it elsewhere, out of sight.
			if (OPENS_CSS_URL.test(text) && !isSearched(node)) {
				context.report({ node, messageId: 'raw' });
			}
		};
		return {
			Literal: (node) => typeof node.value === 'string' && check(node),
			TemplateLiteral: check,
			BinaryExpression: (node) => node.operator === '+' && check(node),
		};
	},
};

/** An attribute value that is still open at the end of `text`, by its quote. */
const openAttributeQuote = (text) => /=\s*(["'])(?:(?!\1)[^<>])*$/u.exec(text)?.[1];

const QUOTE_ESCAPES = { '"': /&(?:quot|#34|#x22);/iu, "'": /&(?:apos|#0?39|#x27);/iu };
const NAMED_TEXT_ESCAPE = /^esc(?:ape)?\w*Text$/u;
const NAMED_ESCAPE = /^esc(?:ape(?:Xml|Html|Markup)?)?$/u;

/** The function a module-level or enclosing declaration gives `name`, seen from `node`. */
function declaredFunction(node, name) {
	for (let scope = node.parent; scope; scope = scope.parent) {
		if (scope.type !== 'BlockStatement' && scope.type !== 'Program') continue;
		const init = constDeclarator(scope.body, name)?.init;
		if (init) return FUNCTION_TYPES.has(init.type) ? init : undefined;
		for (const statement of scope.body) {
			const fn = statement.type === 'ExportNamedDeclaration' ? statement.declaration : statement;
			if (fn?.type === 'FunctionDeclaration' && fn.id?.name === name) return fn;
		}
	}
	return undefined;
}

const noTextEscapeInAttribute = {
	meta: {
		type: 'problem',
		docs: {
			description: 'A value written into a markup attribute is escaped for its quotes as well.',
		},
		messages: {
			attribute:
				'{{name}} leaves the quote that ends this attribute alone, so the value can close it and add markup (js/incomplete-html-attribute-sanitization). Use an escape for attributes, such as escapeXmlAttribute or escapeXmlAttr.',
			name: '{{name}} escapes markup but no quotes, so it is only safe in text. End its name in Text (escapeXmlText), so nobody writes it into an attribute, or escape the quotes too.',
		},
		schema: [],
	},
	create(context) {
		const source = (node) => context.sourceCode.getText(node);
		/** The calls whose result `node` is, on either side of `??`, `||`, `&&` and `?:`. */
		const calls = (node) => {
			const value = unwrap(node);
			if (value?.type === 'CallExpression') return [value];
			if (value?.type === 'LogicalExpression') return [value.left, value.right].flatMap(calls);
			if (value?.type === 'ConditionalExpression')
				return [value.consequent, value.alternate].flatMap(calls);
			return [];
		};
		const leavesQuote = (call, quote) => {
			if (call.callee.type !== 'Identifier') return false;
			const { name } = call.callee;
			const fn = declaredFunction(call, name);
			if (!fn) return NAMED_TEXT_ESCAPE.test(name);
			const text = source(fn);
			return text.includes('&lt;') && !QUOTE_ESCAPES[quote].test(text);
		};
		const check = (node) => {
			if (node.parent?.type === 'BinaryExpression' && node.parent.operator === '+') return;
			let text = '';
			for (const part of partsOf(node)) {
				if (typeof part === 'string') {
					text += part;
					continue;
				}
				const quote = openAttributeQuote(text);
				text += '\u0001';
				if (!quote) continue;
				for (const call of calls(part)) {
					if (leavesQuote(call, quote))
						context.report({
							node: call,
							messageId: 'attribute',
							data: { name: call.callee.name },
						});
				}
			}
		};
		const checkName = (id, fn) => {
			if (id?.type !== 'Identifier' || !NAMED_ESCAPE.test(id.name) || /Text$/u.test(id.name))
				return;
			const text = source(fn);
			if (text.includes('&lt;') && !Object.values(QUOTE_ESCAPES).some((quote) => quote.test(text)))
				context.report({ node: id, messageId: 'name', data: { name: id.name } });
		};
		return {
			TemplateLiteral: check,
			BinaryExpression: (node) => node.operator === '+' && check(node),
			FunctionDeclaration: (node) => checkName(node.id, node),
			VariableDeclarator: (node) =>
				FUNCTION_TYPES.has(node.init?.type) && checkName(node.id, node.init),
		};
	},
};

const NAMESPACE_LOOKUPS = new Set(['lookupNamespaceURI', 'lookupPrefix']);
const LIST_CALLBACKS = new Set('every some map filter forEach flatMap find reduce'.split(' '));

/** The list that the variable `name` goes through at `node`: of a `for` loop or a callback. */
function iteratedList(node, name) {
	for (let inner = node, scope = node.parent; scope; [inner, scope] = [scope, scope.parent]) {
		if (scope.type === 'ForOfStatement' && inner === scope.body) {
			const [declared] = scope.left.declarations ?? [];
			if (bindsName(declared?.id, name)) return scope.right;
		}
		if (!FUNCTION_TYPES.has(scope.type)) continue;
		if (!scope.params.some((parameter) => bindsName(parameter, name))) continue;
		const call = scope.parent;
		const isCallback =
			call?.type === 'CallExpression' && LIST_CALLBACKS.has(propertyName(call.callee));
		return isCallback && call.arguments[0] === scope ? call.callee.object : undefined;
	}
	return undefined;
}

const noRepeatedNamespaceLookup = {
	meta: {
		type: 'problem',
		docs: { description: 'Look up each prefix of a list in markup once.' },
		messages: {
			repeated:
				'Each name of this list is looked up through all the elements around it, and a small file can repeat one a million times. Go through the distinct names: new Set(value.split(...)).',
		},
		schema: [],
	},
	create(context) {
		/** What `list` is made from, through the constant that holds it. */
		const madeFrom = (list) => {
			if (list?.type !== 'Identifier') return list;
			for (let scope = list.parent; scope; scope = scope.parent) {
				if (scope.type !== 'BlockStatement' && scope.type !== 'Program') continue;
				const init = constDeclarator(scope.body, list.name)?.init;
				if (init) return init;
			}
			return undefined;
		};
		return {
			CallExpression(node) {
				const [prefix] = node.arguments;
				if (!NAMESPACE_LOOKUPS.has(propertyName(unwrap(node.callee)))) return;
				if (prefix?.type !== 'Identifier') return;
				const list = madeFrom(iteratedList(node, prefix.name));
				const text = list ? context.sourceCode.getText(list) : '';
				if (/\.split\(/u.test(text) && !/\bnew Set\(/u.test(text))
					context.report({ node, messageId: 'repeated' });
			},
		};
	},
};

export default {
	meta: { name: 'security' },
	rules: {
		'no-url-substring-check': noUrlSubstringCheck,
		'no-identity-replacement': noIdentityReplacement,
		'no-incomplete-escape': noIncompleteEscape,
		'no-message-without-origin-check': noMessageWithoutOriginCheck,
		'no-incomplete-url-scheme-check': noIncompleteUrlSchemeCheck,
		'no-loose-host-regexp': noLooseHostRegExp,
		'no-adjacent-overlapping-runs': noAdjacentOverlappingRuns,
		'no-prototype-polluting-assignment': noPrototypePollutingAssignment,
		'no-entry-keyed-write': noEntryKeyedWrite,
		'no-dynamic-option-copy': noDynamicOptionCopy,
		'no-insecure-randomness': noInsecureRandomness,
		'no-predictable-temp-path': noPredictableTempPath,
		'no-regex-markup-removal': noRegexMarkupRemoval,
		'no-unanchored-trailing-match': noUnanchoredTrailingMatch,
		'no-wildcard-post-message': noWildcardPostMessage,
		'no-exponential-regexp': noExponentialRegExp,
		'no-misleading-regexp-anchor': noMisleadingRegExpAnchor,
		'no-command-line-regexp': noCommandLineRegExp,
		'no-fs-check-then-use': noFsCheckThenUse,
		'no-remote-media-fetch': noRemoteMediaFetch,
		'no-unchecked-resource-src': noUncheckedResourceSrc,
		'no-raw-markup-attribute': noRawMarkupAttribute,
		'no-unchecked-pasted-json': noUncheckedPastedJson,
		'no-unguarded-dom-spec': noUnguardedDomSpec,
		'no-unchecked-part-write': noUncheckedPartWrite,
		'no-raw-css-url': noRawCssUrl,
		'no-text-escape-in-attribute': noTextEscapeInAttribute,
		'no-repeated-namespace-lookup': noRepeatedNamespaceLookup,
	},
};
