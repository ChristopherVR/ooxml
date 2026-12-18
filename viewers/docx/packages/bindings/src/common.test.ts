import { describe, expect, it } from 'vitest';
import '@angular/compiler';
import * as angular from '../../angular/src/index';
import * as reactPackage from '../../react/src/index';
import * as solidPackage from '../../solid/src/index';
import * as svelteRunes from '../../svelte/src/runes.svelte';
import * as svelteRuntime from '../../svelte/src/runtime';
import * as vanilla from '../../vanilla/src/index';
import * as vuePackage from '../../vue/src/index';
import * as common from './common';
import * as svelteEntry from './WordEditor.svelte';
import * as react from './react';
import * as vue from './vue';
import * as solid from './solid';

describe('surface shared by every published framework package', () => {
	it('re-exports the editor configuration and document loading helpers', () => {
		for (const name of [
			'loadDocument',
			'detectDocumentFormat',
			'registerDocxEditor',
			'normalizeEditorLocale',
			'normalizeRibbonActions',
		] as const)
			expect(common[name], name).toBeTypeOf('function');
		expect(common.RIBBON_ACTION_IDS.length).toBeGreaterThan(0);
	});

	it.each<[string, object, string[]]>([
		[
			'React',
			reactPackage,
			[
				'useWordCollaboration',
				'useWordAssistant',
				'useAssistantBridge',
				'OfficeDefaultsProvider',
				'useOfficeDefaults',
				'createAssistantBridge',
			],
		],
		[
			'Vue',
			vuePackage,
			[
				'useWordCollaboration',
				'useWordAssistant',
				'useAssistantBridge',
				'OfficeDefaultsProvider',
				'provideOfficeDefaults',
				'useOfficeDefaults',
				'createAssistantBridge',
			],
		],
		[
			'Solid',
			solidPackage,
			[
				'createWordCollaboration',
				'createWordAssistant',
				'createAssistantBridgeState',
				'OfficeDefaultsProvider',
				'useOfficeDefaults',
				'createAssistantBridge',
			],
		],
		[
			'Angular',
			angular,
			[
				'injectWordCollaboration',
				'injectWordAssistant',
				'provideOfficeDefaults',
				'injectOfficeDefaults',
				'createAssistantBridge',
			],
		],
		['Svelte runes', svelteRunes, ['useWordCollaboration', 'useWordAssistant']],
		['Svelte', svelteEntry, ['setOfficeDefaults', 'getOfficeDefaults']],
		['Svelte runtime', svelteRuntime, ['createAssistantBridge']],
		[
			'vanilla',
			vanilla,
			['createWordCollaboration', 'createWordAssistant', 'createAssistantBridge'],
		],
	])('exports the features beside the editor from %s', (_name, entry, names) => {
		expect(names.filter((name) => !(name in entry))).toEqual([]);
	});

	it('exports each framework component under the documented name', () => {
		expect(react.WordEditor).toBeDefined();
		expect(vue.WordEditor).toBeDefined();
		expect(solid.WordEditor).toBeTypeOf('function');
	});
});
