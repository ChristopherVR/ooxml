// Registers the rule dialogs: conditional formatting (quick rules, rule editor, manager), data
// validation, sort and hyperlink. They load when the first of them is opened.
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { loadDialog } from './on-demand';

const ruleDialogs = (ctx: EditorContext) => loadDialog(ctx, () => import('./rule-dialogs'));

export function registerRuleDialogs(ctx: EditorContext): void {
	const d = ctx.dialogs;
	d.register('cf-quick', async (c, props) => (await ruleDialogs(c))?.cfQuickDialog(c, props));
	d.register('cf-rule', async (c, props) => (await ruleDialogs(c))?.cfRuleDialog(c, props));
	d.register('cf-manager', async (c) => (await ruleDialogs(c))?.cfManagerDialog(c));
	d.register('data-validation', async (c) => (await ruleDialogs(c))?.dataValidationDialog(c));
	d.register('sort', async (c) => (await ruleDialogs(c))?.sortDialog(c));
	d.register('hyperlink', async (c) => (await ruleDialogs(c))?.hyperlinkDialog(c));
}
