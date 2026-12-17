import { describe, expect, it } from 'vitest';
import type { VisioDocument } from 'ooxml-core/visio';
import { describeDiagramActions } from './building-blocks-actions';
import type { ViewerState } from './controller';

const document = {
	format: 'vsdx',
	pages: [{ id: '1', name: 'Page-1' }],
	diagnostics: [],
} as unknown as VisioDocument;
type Input = Parameters<typeof describeDiagramActions>[0];
const base = (patch: Partial<Input> = {}, edit: Partial<ViewerState['edit']> = {}): Input =>
	({
		canEdit: true,
		loading: false,
		document,
		pageIndex: 0,
		zoom: 1,
		selectedShapes: [],
		edit: {
			busy: false,
			sourceAvailable: true,
			canUndo: false,
			canRedo: false,
			dirty: false,
			error: null,
			...edit,
		},
		...patch,
	}) as Input;

describe('describeDiagramActions', () => {
	it('reports not-ready before a drawing loads and while loading', () => {
		expect(describeDiagramActions(base({ document: null })).undo).toEqual({
			available: false,
			reason: 'not-ready',
			needsHostUi: false,
		});
		expect(describeDiagramActions(base({ loading: true })).paste.reason).toBe('not-ready');
	});
	it('orders the gate: busy, then read-only, then no-source', () => {
		expect(describeDiagramActions(base({}, { busy: true })).paste.reason).toBe('busy');
		expect(describeDiagramActions(base({ canEdit: false })).paste.reason).toBe('read-only');
		expect(describeDiagramActions(base({}, { sourceAvailable: false })).paste.reason).toBe(
			'no-source',
		);
		// Copy reads the drawing, so read-only permission does not stop it.
		const selected = base({ canEdit: false, selectedShapes: [{ id: '2', name: 'Box' }] });
		expect(describeDiagramActions(selected).copy.available).toBe(true);
	});
	it('explains selection, grouping, history and zoom limits', () => {
		const actions = describeDiagramActions(
			base({ zoom: 8, selectedShapes: [{ id: '2', name: 'Box' }] }),
		);
		expect(actions.delete.available).toBe(true);
		expect(actions.group.reason).toBe('needs-multiple');
		expect(actions.undo.reason).toBe('nothing-to-undo');
		expect(actions.redo.reason).toBe('nothing-to-redo');
		expect(actions.zoomIn.reason).toBe('zoom-limit');
		expect(actions.zoomOut.available).toBe(true);
		expect(describeDiagramActions(base()).duplicate.reason).toBe('no-selection');
		const offPage = base({ selectedShapes: [{ id: '2', name: 'Box', pageId: '9' }] });
		expect(describeDiagramActions(offPage).delete.reason).toBe('off-page');
	});
	it('marks host dialogs as needing host UI and not-enabled without a callback', () => {
		const actions = describeDiagramActions(base(), { onOpenFile: () => {} });
		expect(actions.openFile).toEqual({ available: true, needsHostUi: true });
		expect(actions.share).toEqual({ available: false, reason: 'not-enabled', needsHostUi: true });
	});
});
