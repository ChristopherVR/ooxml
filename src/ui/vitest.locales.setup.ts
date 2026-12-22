// Word, Visio, Teams, the chart Format pane and the Share dialog load a display language's dictionary on first use,
// so a page in English never downloads the others. Tests that assert translated UI switch languages synchronously, so
// every dictionary is loaded before a test file runs (once per worker: the modules stay cached).
import { loadShareDialogLabels } from './src/dialog/share-dialog-locales';
import { loadChartFormatStrings } from './src/chart/format-pane-strings';
import { EDITOR_LOCALES } from './src/docx/localization';
import { loadEditorStrings } from './src/docx/localization-strings';
import { TEAMS_LOCALES, loadTeamsMessages } from './src/teams/i18n/translator';
import { VISIO_LOCALES, loadVisioRibbonStrings } from './src/visio/ribbon-locale';

await Promise.all([
	loadShareDialogLabels(),
	loadChartFormatStrings(),
	...EDITOR_LOCALES.map((locale) => loadEditorStrings(locale)),
	...TEAMS_LOCALES.map((locale) => loadTeamsMessages(locale)),
	...VISIO_LOCALES.map((locale) => loadVisioRibbonStrings(locale)),
]);
