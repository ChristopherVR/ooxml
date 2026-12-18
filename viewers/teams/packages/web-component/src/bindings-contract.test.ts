// @vitest-environment node
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { angularOutputName, handleKeys, optionNames, propKeys } from 'ooxml-ui/bindings';
import { describe, expect, it } from 'vitest';
import { TEAMS_CONTRACT } from './index';

// The framework libraries are not installed in this package, so the component bindings are
// checked at the source: every one routes props, events and the host class through bindTeams,
// directly (Angular) or through mountTeamsElement (the shared React, Vue and Solid factories,
// Svelte and vanilla).
const bindings = {
	react: 'react/src/index.ts',
	vue: 'vue/src/index.ts',
	solid: 'solid/src/index.ts',
	svelte: 'svelte/src/Teams.svelte',
	angular: 'angular/src/index.ts',
	vanilla: 'vanilla/src/index.ts',
} as const;
const classProp = {
	react: /className/,
	vue: /mirrorClass\(host/,
	solid: /target\.class \?\? target\.className/,
	svelte: /svelteTeamsOptions\(props, defaults\(\)\)/,
	angular: /readonly className = input</,
	vanilla: /TeamsElementProps/,
} as const;

describe.each(Object.entries(bindings))('%s binding', (name, file) => {
	const source = readFileSync(resolve(process.cwd(), 'packages', file), 'utf8');
	it('uses the shared bindTeams wiring instead of its own copy', () => {
		expect(source).toMatch(/bindTeams\(|mountTeamsElement\(/);
		expect(source).not.toContain('applyTeamsProps(');
		expect(source).not.toContain('listenTeamsEvents(');
	});
	it('accepts a host class', () => {
		expect(source).toMatch(classProp[name as keyof typeof classProp]);
	});
});

// The props and events of every binding against TEAMS_CONTRACT. The bindings that name their
// props one by one (Vue, Angular) are read at the source; the others pass every prop through
// pickTeamsProps, which reads the contract.
describe('contract parity', () => {
	const read = (file: string): string =>
		readFileSync(resolve(process.cwd(), 'packages', file), 'utf8');
	const sorted = (values: Iterable<string>) => [...values].sort();
	const options = optionNames(TEAMS_CONTRACT);
	it('lists the shared props, including locale', () => {
		expect(sorted(propKeys(TEAMS_CONTRACT))).toEqual(
			sorted([
				'config',
				'embeds',
				'locale',
				'openers',
				'theme',
				'uploadFile',
				'userId',
				'userName',
				'workspaceId',
			]),
		);
	});
	it('Vue declares one prop per key and emits one event per handler', () => {
		const source = read('vue/src/index.ts');
		const props = /props: \{([\s\S]*?)\n\t\},/u.exec(source)?.[1] ?? '';
		const names = [...props.matchAll(/^\t\t(\w+):/gmu)].map((match) => match[1]!);
		expect(sorted(names)).toEqual(sorted(propKeys(TEAMS_CONTRACT)));
		// One emit per handler, named from the contract (`onOpenFile` is `open-file`).
		expect(source).toContain('emits: optionNames(TEAMS_CONTRACT).map(emitName)');
		expect(source).toContain('defineVueBinding(');
	});
	it('Angular has one signal input per key (plus className) and one output per handler', () => {
		const source = read('angular/src/index.ts');
		const inputs = [...source.matchAll(/readonly (\w+) = input</gu)].map((match) => match[1]!);
		expect(sorted(inputs)).toEqual(sorted([...propKeys(TEAMS_CONTRACT), 'className']));
		const outputs = [...source.matchAll(/readonly (\w+) = output</gu)].map((match) => match[1]!);
		expect(sorted(outputs)).toEqual(sorted(options.map(angularOutputName)));
	});
});

// Every binding exposes the same handle: the factories and Angular install TEAMS_HANDLE, vanilla
// returns mountTeamsElement's handle, and Svelte exports one function per member.
describe('handle parity', () => {
	const read = (file: string): string =>
		readFileSync(resolve(process.cwd(), 'packages', file), 'utf8');
	it.each(['react/src/index.ts', 'vue/src/index.ts', 'solid/src/index.ts', 'angular/src/index.ts'])(
		'%s installs TEAMS_HANDLE',
		(file) => expect(read(file)).toMatch(/handle: TEAMS_HANDLE/u),
	);
	it('Svelte exports a function for every handle member', () => {
		const source = read('svelte/src/Teams.svelte');
		for (const key of handleKeys(TEAMS_CONTRACT.handle)) {
			const name = key === 'element' ? 'getElement' : key === 'client' ? 'getClient' : key;
			expect(source, key).toMatch(new RegExp(`export const ${name}\\b`, 'u'));
		}
	});
	it('vanilla returns the mounted element handle', () => {
		expect(read('vanilla/src/index.ts')).toContain('mountTeamsElement(container, props)');
	});
});
