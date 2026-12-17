// @vitest-environment happy-dom
/**
 * File > Info on a read-only deck: the shared `customizeBackstageCards` gate drops the
 * cards that change the file (Protect Presentation, Embed Fonts, Version History), for
 * the binding's own edit state and for `capabilities.edit: false`, as the overflow menu does.
 */
import type { ViewerCustomization } from 'ooxml-ui/pptx';
import { resolveCustomization } from 'ooxml-ui/pptx';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

vi.mock(import('../../i18n/use-translation'), () => ({
	useTranslation: () => ({ t: (key: string) => key }),
}));

const { BackstageCards } = await import('./file-backstage-cards');
const { ViewerCustomizationContext } = await import('../viewer-customization-context');
type FileSectionProps = import('./file-backstage-parts').FileSectionProps;

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
});

afterEach(() => {
	act(() => root.unmount());
	container.remove();
	globalThis.IS_REACT_ACT_ENVIRONMENT = false;
});

function render(
	page: 'info' | 'saveAs',
	overrides: Partial<FileSectionProps>,
	customization: ViewerCustomization = {},
): string[] {
	const noop = (): void => {};
	const props = {
		onClose: noop,
		onCreatePresentation: noop,
		onExportPng: noop,
		onExportPdf: noop,
		onExportVideo: noop,
		onExportGif: noop,
		onExportJson: noop,
		onSaveAsPptx: noop,
		onSaveAsPpsx: noop,
		onSaveAsPptm: noop,
		onSaveAsPpt: noop,
		hasMacros: true,
		onCopySlideAsImage: noop,
		onPrint: noop,
		...overrides,
	} as FileSectionProps;
	act(() =>
		root.render(
			<ViewerCustomizationContext.Provider value={resolveCustomization(customization)}>
				<BackstageCards page={page} props={props} run={noop} />
			</ViewerCustomizationContext.Provider>,
		),
	);
	return Array.from(container.querySelectorAll('strong')).flatMap(
		(node) => /pptx\.backstage\.card\.(\w+)\.title/.exec(node.textContent ?? '')?.slice(1, 2) ?? [],
	);
}

describe('file > Info cards on a read-only deck', () => {
	it('keeps every Info card on an editable deck', () => {
		expect(render('info', { canEdit: true })).toStrictEqual([
			'protect',
			'inspect',
			'embedFonts',
			'signatures',
			'versionHistory',
		]);
	});

	it('drops the commands that change the file when the deck is read-only', () => {
		expect(render('info', { canEdit: false })).toStrictEqual(['inspect', 'signatures']);
		expect(render('info', { canEdit: true }, { capabilities: { edit: false } })).toStrictEqual([
			'inspect',
			'signatures',
		]);
	});

	it('offers Save as .pptm only for a deck with macros', () => {
		expect(render('saveAs', { hasMacros: false })).not.toContain('saveAsPptm');
		expect(render('saveAs', { hasMacros: true })).toContain('saveAsPptm');
	});
});
