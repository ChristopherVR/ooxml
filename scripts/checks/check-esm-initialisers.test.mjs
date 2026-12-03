import assert from 'node:assert/strict';
import { test } from 'node:test';
import { unassignedVars } from './check-esm-initialisers.mjs';

test('reports a hoisted var whose initialiser was dropped', () => {
	const code = [
		'function build(id) {',
		'  return escapeAttr2(id);',
		'}',
		'var escapeAttr2;',
		'',
	].join('\n');
	assert.deepEqual(unassignedVars(code), ['escapeAttr2']);
});

test('accepts vars assigned in a lazy initialiser or at the declaration', () => {
	const code = [
		'var NS;',
		'var $meta;',
		'var init_namespaces = __esm({',
		'  "xml/namespaces.ts"() {',
		'    NS = { a: 1 };',
		'    $meta = 2;',
		'  }',
		'});',
		'var other = 1;',
		'',
	].join('\n');
	assert.deepEqual(unassignedVars(code), []);
});

test('a comparison or an arrow is not an assignment', () => {
	assert.deepEqual(unassignedVars('var x;\nif (x === 1) {}\nconst f = (x) => x;\n'), ['x']);
});

test('a name is matched literally, its regular-expression characters escaped', () => {
	assert.deepEqual(unassignedVars('var $a;\n$a = 1;\n'), []);
	assert.deepEqual(unassignedVars('var a$b;\nxa$b = 1;\n'), ['a$b']);
});
