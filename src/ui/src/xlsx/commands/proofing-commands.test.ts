import { expect, it } from 'vitest';
import { createWorkbook } from 'ooxml-core/xlsx';
import { reviewCommands } from './review';
import { windowCommands } from './window';
import { createTestContext } from './test-support';
import { provideCustomization, resolveExcelCustomization } from '../customization';

it('disables Spelling, Thesaurus and Translate with a reason until the host supplies providers', () => {
	const ctx = createTestContext(createWorkbook({ sheets: ['S'] }));
	ctx.commands.registerAll(reviewCommands());
	provideCustomization(ctx, () => resolveExcelCustomization());
	for (const id of ['review.spelling', 'review.thesaurus', 'review.translate']) {
		expect(ctx.commands.isEnabled(id)).toBe(false);
		expect(ctx.commands.get(id)?.unavailable).toBe(
			'Your host did not configure this proofing service.',
		);
	}
	const providers = {
		spelling: { check: async () => ({}) },
		thesaurus: { lookup: async () => [] },
		translation: { languages: [{ code: 'fr', name: 'French' }], translate: async (t: string) => t },
	};
	provideCustomization(ctx, () => resolveExcelCustomization({ proofing: providers }));
	for (const id of ['review.spelling', 'review.thesaurus', 'review.translate'])
		expect(ctx.commands.isEnabled(id)).toBe(true);
	ctx.setReadOnly(true);
	expect(ctx.commands.isEnabled('review.spelling')).toBe(false);
});

it('hides Help buttons without a link and disables the window commands without a second window', () => {
	const none = resolveExcelCustomization();
	expect([...none.hiddenHelp]).toEqual(['help.help', 'help.training', 'help.feedback']);
	const some = resolveExcelCustomization({
		help: { help: 'https://example.com/help', feedback: () => {} },
	});
	expect(some.hiddenHelp.has('help.help')).toBe(false);
	expect(some.hiddenHelp.has('help.feedback')).toBe(false);
	expect(some.hiddenHelp.has('help.training')).toBe(true);
	const bad = resolveExcelCustomization({ help: { help: 'javascript:alert(1)' } });
	expect(bad.hiddenHelp.has('help.help')).toBe(true);
	const ctx = createTestContext(createWorkbook({ sheets: ['S'] }));
	ctx.commands.registerAll(windowCommands());
	for (const id of ['view.new-window', 'view.arrange-all', 'view.side-by-side'])
		expect(ctx.commands.isEnabled(id)).toBe(false);
	expect(ctx.commands.isEnabled('view.macros')).toBe(true);
	ctx.host.setAttribute('disable-macros', '');
	expect(ctx.commands.isEnabled('view.macros')).toBe(false);
});
