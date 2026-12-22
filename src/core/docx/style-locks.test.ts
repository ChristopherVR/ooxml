import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { paragraph, run, template } from './mail-merge/test-fixture';
import { loadDocx } from './parse';
import { WORD_NS } from './xml';
import { styleLockChoices, styleLocks, withStyleLocks } from './style-locks';

const opened = () =>
	template(paragraph(run('text')), {
		'word/styles.xml': `<w:styles xmlns:w="${WORD_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
	});

describe('choosing the styles formatting protection allows', () => {
	it('locks a defined and a built-in style, and unlocks them', async () => {
		const { model } = await opened();
		const defined = 'Normal';
		const builtin = styleLockChoices(model).find(
			({ id }) => !model.paragraphStyles!.styles[id] && !model.characterStyles?.styles[id],
		)!.id;
		const locked = withStyleLocks(
			model,
			new Map([
				[defined, true],
				[builtin, true],
			]),
		);
		expect(styleLocks(locked).locked(defined)).toBe(true);
		expect(styleLocks(locked).locked(builtin)).toBe(true);
		expect(styleLockChoices(locked).filter((style) => style.locked)).toHaveLength(2);
		const open = withStyleLocks(
			locked,
			new Map([
				[defined, false],
				[builtin, false],
			]),
		);
		expect(styleLockChoices(open).some((style) => style.locked)).toBe(false);
		expect(withStyleLocks(model, new Map([[defined, false]]))).toBe(model);
	});

	it('writes w:locked, the latent table and the theme and style set locks', async () => {
		const loaded = await opened();
		const id = 'Normal';
		const builtin = styleLockChoices(loaded.model).find(
			(style) =>
				!loaded.model.paragraphStyles!.styles[style.id] &&
				!loaded.model.characterStyles?.styles[style.id],
		)!;
		const changed = withStyleLocks(
			{ ...loaded.model, styleLockTheme: true, styleLockQFSet: true },
			new Map([
				[id, true],
				[builtin.id, true],
			]),
		);
		const bytes = await loaded.save(changed);
		const zip = await JSZip.loadAsync(bytes);
		const styles = await zip.file('word/styles.xml')!.async('string');
		expect(styles).toMatch(/<w:locked\/>|<w:locked w:val="(?:1|true)"\/>/);
		const settings = await zip.file('word/settings.xml')!.async('string');
		expect(settings).toMatch(/<w:styleLockTheme[^>]*><w:styleLockQFSet/);
		const again = (await loadDocx(bytes)).model;
		expect(again.styleLockTheme).toBe(true);
		expect(again.styleLockQFSet).toBe(true);
		const { styleLockQFSet: _lock, ...unlocked } = again;
		const reopened = await loadDocx(bytes);
		const without = (await loadDocx(await reopened.save(unlocked))).model;
		expect(without.styleLockQFSet).toBeUndefined();
		expect(without.styleLockTheme).toBe(true);
		expect(styleLocks(again).locked(id)).toBe(true);
		expect(styleLocks(again).locked(builtin.id)).toBe(true);
	});
});
