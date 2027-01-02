/**
 * Options > Advanced > "Prompt to keep ink annotations when exiting": off
 * must discard the ink silently instead of always opening the keep/discard
 * dialog. Source-text guard, matching `PresentationOverlays.svelte.test.ts`:
 * this cluster wires reactive `$effect`s from Svelte 5 runes, which vitest
 * cannot mount outside a component, so the pure wiring is asserted as text.
 */
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { describe, expect, it } from 'vitest';

const source = readFileSync(
	resolve(process.cwd(), 'src/viewer/state/create-viewer-state-presentation.svelte.ts'),
	'utf8',
);

describe('presentation cluster: rehearse timings', () => {
	it('ends a rehearsal only when a show ends, not while its show still starts', () => {
		expect(source).toContain('if (wasPresenting !== presenting) {');
		expect(source).toContain('parityUi.rehearse.showChanged(presenting, viewer.current)');
		expect(source).not.toContain('!presenting && parityUi.rehearse.active');
	});
});

describe('presentation cluster: prompt to keep ink annotations', () => {
	it('gates the keep/discard dialog on the option, and on a deck that can keep the ink', () => {
		const asks = /asksAboutInk\(\{(?<input>[\s\S]*?)\}\)/u.exec(source)?.groups?.['input'];
		expect(asks).toContain(
			'prompt: optionsState.options.advanced.slideShowPromptKeepInkAnnotations',
		);
		expect(asks).toMatch(/canEdit: untrack\(\(\) => editor\.editable\)/u);
	});

	it('discards the ink silently instead of opening the dialog when it does not ask', () => {
		const guard = /if \(asks\) \{(?<onBranch>[^}]*)\} else \{(?<offBranch>[^}]*)\}/u.exec(source);
		expect(guard?.groups?.['onBranch']).toContain('parityUi.keepAnnotationsOpen = true');
		expect(guard?.groups?.['offBranch']).toContain('parityUi.annotations.clear()');
	});
});
