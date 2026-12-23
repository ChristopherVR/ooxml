import type { RibbonGalleryPlacement } from 'ooxml-ui/pptx';
import { CONTEXTUAL_TAB_GROUPS } from 'ooxml-ui/pptx';
// @vitest-environment happy-dom
/**
 * Table Design > Draw Borders in React: the pen the viewer keeps (one per
 * `useRibbonGalleryCommands`) is what Borders draws with, and the colour
 * galleries show the viewer's Recent Colors.
 */
import type { PptxElement } from 'pptx-viewer-core';
import React, { act, useRef, useState } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

vi.mock(import('../../i18n/use-translation'), () => ({
	useTranslation: () => ({ t: (key: string) => key }),
}));

const { RibbonGallery } = await import('./RibbonGallery');
const { RibbonGalleryCommandsContext } = await import('../ribbon-gallery-context');
const { useRibbonGalleryCommands } = await import('../../hooks/useRibbonGalleryCommands');

const [STYLES, DRAW] = CONTEXTUAL_TAB_GROUPS.tableDesign;
const placement = (gallery: string): RibbonGalleryPlacement =>
	[...(STYLES?.galleries ?? []), ...(DRAW?.galleries ?? [])].find(
		(entry) => entry.gallery === gallery,
	) as RibbonGalleryPlacement;

function table(): PptxElement {
	return {
		id: 't1',
		type: 'table',
		x: 0,
		y: 0,
		width: 100,
		height: 40,
		tableData: { columnWidths: [1], rows: [{ height: 20, cells: [{ text: 'a' }] }] },
	} as unknown as PptxElement;
}

let container: HTMLDivElement;
let root: Root;
const updates: Array<Partial<PptxElement>> = [];
const inserted: PptxElement[] = [];
let commandsNow: ReturnType<typeof useRibbonGalleryCommands> | undefined;

beforeEach(() => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
	updates.length = 0;
	inserted.length = 0;
	commandsNow = undefined;
});

afterEach(async () => {
	act(() => root.unmount());
	container.remove();
	globalThis.IS_REACT_ACT_ENVIRONMENT = false;
	await vi.dynamicImportSettled();
});

function Harness({ recentColors }: { recentColors?: string[] }) {
	const [element, setElement] = useState<PptxElement>(table);
	const handlerRef = useRef(null);
	const commands = useRibbonGalleryCommands({
		selectedElement: element,
		theme: undefined,
		themeColorMap: undefined,
		handlerRef,
		editable: true,
		recentColors,
		updateElementById: (_id, patch) => {
			updates.push(patch);
			setElement((prev) => ({ ...prev, ...patch }) as PptxElement);
		},
		insertElement: (added) => inserted.push(added),
		updateThemeColorScheme: vi.fn<() => Promise<void>>(),
		updateThemeFontScheme: vi.fn<() => Promise<void>>(),
	});
	commandsNow = commands;
	return (
		<RibbonGalleryCommandsContext.Provider value={commands}>
			<RibbonGallery placement={placement('tablePenWeight')} />
			<RibbonGallery placement={placement('tableBorders')} />
			<RibbonGallery placement={placement('tableShading')} />
		</RibbonGalleryCommandsContext.Provider>
	);
}

function pick(gallery: string, item: string): void {
	const trigger = container.querySelector<HTMLButtonElement>(`[data-ribbon-gallery="${gallery}"]`);
	act(() => trigger?.click());
	const tile = container.querySelector<HTMLButtonElement>(
		`[data-ribbon-gallery-popup="${gallery}"] [data-gallery-item="${item}"]`,
	);
	if (!tile) throw new Error(`no ${item} in ${gallery}`);
	act(() => tile.click());
}

describe('table Draw Borders pen', () => {
	it('draws Borders with the pen weight picked in Pen Weight', () => {
		act(() => root.render(<Harness />));
		pick('tablePenWeight', '3');
		expect(updates).toHaveLength(0);
		pick('tableBorders', 'topBorder');
		const data = (
			updates[0] as { tableData: { rows: Array<{ cells: Array<{ style?: object }> }> } }
		).tableData;
		expect(data.rows[0]?.cells[0]?.style).toMatchObject({ borderTopWidth: 4 });
	});

	it('shows the Recent Colors it is given in Shading', () => {
		act(() => root.render(<Harness recentColors={['#3A7BD5']} />));
		const trigger = container.querySelector<HTMLButtonElement>(
			'[data-ribbon-gallery="tableShading"]',
		);
		act(() => trigger?.click());
		expect(container.querySelector('[data-gallery-item="recent-3a7bd5"]')).not.toBeNull();
	});

	it('adds a table a gallery made', () => {
		act(() => root.render(<Harness />));
		const drawn = { ...table(), id: 't2' } as PptxElement;
		act(() => commandsNow?.dispatch({ kind: 'insertElement', element: drawn }));
		expect(inserted).toEqual([drawn]);
		expect(updates).toHaveLength(0);
	});
});
