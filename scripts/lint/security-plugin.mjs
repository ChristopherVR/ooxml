/* oxlint-disable security/no-incomplete-url-scheme-check -- the rule names the scheme it looks for */
/**
 * Oxlint plugin: the patterns code scanning (CodeQL) has flagged in this repository, caught at lint
 * time. Each rule is a syntactic approximation of one CodeQL query; it cannot follow data flow, so
 * it errs towards the shape that produced real alerts here. `scripts/lint/security-lint.mjs` runs it
 * (with eslint-plugin-regexp for polynomial regular expressions) against a baseline that may only
 * shrink; see `docs/project/security-lint.md`.
 */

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

const noUrlSubstringCheck = {
	meta: {
		type: 'problem',
		docs: {
			description: 'Do not decide on a URL or namespace by searching for it as a substring.',
		},
		messages: {
			url: "'{{value}}' can appear anywhere in the text, with any host around it. Parse it (new URL(...).host, or the parsed XML root's namespaceURI) and compare exactly, or skip cheaply on a fragment that is not a URL.",
		},
		schema: [],
	},
	create(context) {
		const strings = trackModuleStrings(context);
		return {
			Program: strings.Program,
			CallExpression(node) {
				const name = methodName(node);
				if (name !== 'includes' && name !== 'indexOf' && name !== 'lastIndexOf') return;
				const value = strings.resolve(node.arguments[0]);
				if (value !== undefined && URL_LIKE.test(value)) {
					context.report({ node, messageId: 'url', data: { value } });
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

// Characters an escape routine must replace everywhere, not once.
const ESCAPED = new Set(['\\', "'", '"', '`', '<', '>', '&', '\n', '\r']);

/** Whether a regular expression source only matches characters an escape routine replaces. */
function escapesOnly(pattern) {
	const text = literalText(pattern);
	if (text !== undefined) return text.length === 1 && ESCAPED.has(text);
	const set = /^\[((?:\\.|[^\]\\])+)\]$/.exec(pattern)?.[1];
	if (!set || set.startsWith('^')) return false;
	const chars = set.replace(/\\(.)/g, (_, c) => (c === 'n' ? '\n' : c === 'r' ? '\r' : c));
	return [...chars].every((c) => ESCAPED.has(c));
}

const noIncompleteEscape = {
	meta: {
		type: 'problem',
		docs: { description: 'Escape every occurrence of a special character, not the first.' },
		messages: {
			first:
				"This replaces only the first '{{value}}'. Use replaceAll, or a regular expression with the g flag.",
		},
		schema: [],
	},
	create(context) {
		return {
			CallExpression(node) {
				if (methodName(node) !== 'replace') return;
				const pattern = node.arguments[0];
				const text = staticString(pattern);
				if (text !== undefined) {
					if (text.length === 1 && ESCAPED.has(text)) {
						context.report({ node, messageId: 'first', data: { value: JSON.stringify(text) } });
					}
					return;
				}
				const regex = staticRegExp(pattern);
				if (
					regex &&
					!regex.flags.includes('g') &&
					!regex.flags.includes('y') &&
					escapesOnly(regex.pattern)
				) {
					context.report({ node, messageId: 'first', data: { value: regex.pattern } });
				}
			},
		};
	},
};

const GLOBAL_TARGETS = new Set(['window', 'self', 'globalThis', 'top', 'parent']);

/** Whether a `message` listener is registered on the window or worker global scope. */
function isGlobalTarget(callee) {
	if (callee.type === 'Identifier') return true;
	return callee.type === 'MemberExpression' && callee.object.type === 'Identifier'
		? GLOBAL_TARGETS.has(callee.object.name)
		: false;
}

const noMessageWithoutOriginCheck = {
	meta: {
		type: 'problem',
		docs: { description: 'A window or worker-scope message listener checks who sent the message.' },
		messages: {
			origin:
				'A message handler on the global scope must check event.origin (or event.source) before it acts: any page or frame can post to it.',
		},
		schema: [],
	},
	create(context) {
		const source = context.sourceCode ?? context.getSourceCode();
		const check = (handler, node) => {
			if (
				handler &&
				(handler.type === 'ArrowFunctionExpression' || handler.type === 'FunctionExpression') &&
				!/\.(?:origin|source)\b|\b(?:origin|source)\b\s*[,}]/.test(source.getText(handler))
			) {
				context.report({ node, messageId: 'origin' });
			}
		};
		return {
			CallExpression(node) {
				const name = node.callee.type === 'Identifier' ? node.callee.name : methodName(node);
				if (name !== 'addEventListener' || staticString(node.arguments[0]) !== 'message') return;
				if (!isGlobalTarget(node.callee)) return;
				check(node.arguments[1], node);
			},
			AssignmentExpression(node) {
				const target = node.left;
				const global =
					target.type === 'MemberExpression' &&
					propertyName(target) === 'onmessage' &&
					target.object.type === 'Identifier' &&
					GLOBAL_TARGETS.has(target.object.name);
				const bare = target.type === 'Identifier' && target.name === 'onmessage';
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

function isIndexLike(key) {
	if (key.type === 'Identifier') return INDEX_NAME.test(key.name);
	// `pos[0]`, `point.x`: a part of a coordinate.
	if (key.type === 'MemberExpression') {
		return key.computed ? key.property.type === 'Literal' : INDEX_NAME.test(key.property.name);
	}
	return false;
}

function isDynamicMember(node) {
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
		},
		schema: [],
	},
	create(context) {
		const check = (target, node) => {
			if (isDynamicMember(target) && isDynamicMember(target.object)) {
				context.report({ node, messageId: 'nested' });
			}
		};
		return {
			AssignmentExpression(node) {
				check(node.left, node);
			},
			UnaryExpression(node) {
				if (node.operator === 'delete') check(node.argument, node);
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

/** Whether `node` runs in a loop of its own function: the repeat-until-stable removal idiom. */
function insideLoop(node) {
	for (let at = node.parent; at; at = at.parent) {
		if (/^(?:For|ForIn|ForOf|While|DoWhile)Statement$/.test(at.type)) return true;
		if (/Function/.test(at.type)) return false;
	}
	return false;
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
				const regex = staticRegExp(node.arguments[0]);
				if (!regex || insideLoop(node)) return;
				const pattern = regex.pattern.toLowerCase();
				if (
					/<(?:\/?\??script|!--|\/?\\?\[\^?>|\/?\\?w|\/?\[a-z|\/?\.)/.test(pattern) ||
					pattern.includes('-->')
				) {
					context.report({ node, messageId: 'markup' });
				}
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
		'no-prototype-polluting-assignment': noPrototypePollutingAssignment,
		'no-insecure-randomness': noInsecureRandomness,
		'no-predictable-temp-path': noPredictableTempPath,
		'no-regex-markup-removal': noRegexMarkupRemoval,
	},
};
