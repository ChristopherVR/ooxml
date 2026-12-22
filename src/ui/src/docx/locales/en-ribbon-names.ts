/**
 * Accessible names of ribbon commands whose caption is shorter than the command's own label. A
 * name must contain the caption it shows (WCAG 2.5.3), and the label it replaces is still shown
 * elsewhere (menus, dialogs, tooltips), so each such command gets its own name key here.
 */
export const enRibbonNames = {
	'ribbon.name.insertPictures': 'Insert pictures',
	'ribbon.name.formatPicture': 'Format picture',
	'ribbon.name.updateToc': 'Update table of contents',
	'ribbon.name.nextPageBreak': 'Next page section break',
	'ribbon.name.continuousBreak': 'Continuous section break',
	'ribbon.name.evenPageBreak': 'Even page section break',
	'ribbon.name.oddPageBreak': 'Odd page section break',
	'ribbon.name.showHiddenText': 'Show hidden text',
	'ribbon.name.navigationPane': 'Navigation pane',
	'ribbon.name.pageThumbnails': 'Page thumbnails',
	'ribbon.name.tableProperties': 'Table properties',
	'ribbon.name.selectAll': 'Select all',
} as const;
