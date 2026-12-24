import { describe, expect, it } from 'vitest';

import { buildTitleBarState } from './title-bar-state';

describe('live changes', () => {
	it('take over the switch and the status, whatever the host says about autosave', () => {
		const live = {
			isEnabled: false,
			label: 'AutoSave',
			stateLabel: 'Off',
			hint: 'Hint',
			status: 'Off',
			tone: 'idle' as const,
		};
		const { autosave } = buildTitleBarState({
			editing: true,
			isDirty: false,
			autosaveEnabled: true,
			autosaveToggleAvailable: false,
			live,
			canUndo: false,
			canRedo: false,
			quickAccess: { visible: true, position: 'above', showCommandLabels: false, commandIds: [] },
			translate: (key) => key,
		});
		expect(autosave).toMatchObject({ enabled: false, toggleAvailable: true, tone: 'idle', live });
	});
});
