// Registers the navigation, names and information dialogs.
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { openErrorChecking, openEvaluateFormula } from './audit-dialogs';
import { openCreateNames } from './create-names';
import { type DefineNameProps, openDefineName } from './define-name';
import { type FindReplaceProps, openFindReplace } from './find-replace';
import { openGoTo, openGoToSpecial } from './go-to';
import { type InsertFunctionProps, openInsertFunction } from './insert-function';
import { openNameManager } from './name-manager';
import { loadDialog } from './on-demand';
import { openStatistics } from './statistics';

const obj = <T>(props: unknown): T =>
	props && typeof props === 'object' ? (props as T) : ({} as T);

/** The dialogs that only show text, most of it the feature list, load when one is opened. */
const helpDialogs = (ctx: EditorContext) => loadDialog(ctx, () => import('./help-dialogs'));

export function registerNavigationDialogs(ctx: EditorContext): void {
	const d = ctx.dialogs;
	d.register('find-replace', (c, p) => openFindReplace(c, obj<FindReplaceProps>(p)));
	d.register('evaluate-formula', (c) => openEvaluateFormula(c));
	d.register('error-checking', (c) => openErrorChecking(c));
	d.register('go-to', (c) => openGoTo(c));
	d.register('go-to-special', (c) => openGoToSpecial(c));
	d.register('insert-function', (c, p) => openInsertFunction(c, obj<InsertFunctionProps>(p)));
	d.register('name-manager', (c) => openNameManager(c));
	d.register('define-name', (c, p) => openDefineName(c, obj<DefineNameProps>(p)));
	d.register('create-names', (c) => openCreateNames(c));
	d.register('workbook-statistics', (c) => openStatistics(c));
	d.register('shortcut-help', async (c) => (await helpDialogs(c))?.openShortcutHelp(c));
	d.register('feature-status', async (c) => (await helpDialogs(c))?.openFeatureStatus(c));
}
