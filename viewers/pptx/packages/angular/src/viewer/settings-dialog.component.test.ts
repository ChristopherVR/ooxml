import { beforeEach, describe, expect, it } from 'vitest';

import { ViewerOptionsService } from './viewer-options.service';

describe('viewerOptionsService', () => {
	beforeEach(() => localStorage.clear());

	it('applies a value and reflects it in the reactive snapshot', () => {
		const service = new ViewerOptionsService();
		expect(service.options().advanced.showGrid).toBeFalsy();
		service.setValue('advanced', 'showGrid', true);
		expect(service.options().advanced.showGrid).toBeTruthy();
	});

	it('never hides the File tab and resets a group to defaults', () => {
		const service = new ViewerOptionsService();
		service.setRibbonTabHidden('file', true);
		service.setRibbonTabHidden('review', true);
		expect(service.options().ribbon.hiddenTabIds).toStrictEqual(['review']);
		service.reset('ribbon');
		expect(service.options().ribbon.hiddenTabIds).toStrictEqual([]);
	});

	it('persists changes across service instances', () => {
		new ViewerOptionsService().setValue('advanced', 'maximumUndoSteps', 42);
		expect(new ViewerOptionsService().options().advanced.maximumUndoSteps).toBe(42);
	});

	it('keeps a Customize Ribbon layout until the ribbon is reset', () => {
		const service = new ViewerOptionsService();
		service.setRibbonLayout({
			hidden: [],
			hiddenTabs: ['review'],
			tabs: ['view', 'home'],
			names: { home: 'Start' },
			groups: {},
			commands: {},
		});
		expect(service.options().ribbon.hiddenTabIds).toStrictEqual(['review']);
		expect(service.options().ribbon.tabLayout).toContain('Start');
		service.reset('ribbon');
		expect(service.options().ribbon.tabLayout).toBe('');
	});
});
