import { resolveCustomization } from 'ooxml-ui/pptx';
import type { ViewerCustomization } from 'ooxml-ui/pptx';
/**
 * #1134 / #1135: the "More options" menu leaves out what the host's
 * customisation and a read-only deck do not allow, through the shared
 * `isOverflowMenuEntryAvailable`.
 */
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it, vi } from 'vitest';

import { ViewerCustomizationContext } from '../viewer-customization-context';
import type { OverflowMenuProps } from './OverflowMenu';

vi.mock(import('../../i18n/use-translation'), () => ({
	useTranslation: () => ({ t: (key: string) => key }),
}));

const { OverflowMenu } = await import('./OverflowMenu');

function props(overrides: Partial<OverflowMenuProps> = {}): OverflowMenuProps {
	const noop = vi.fn();
	return {
		onExportPng: noop,
		onExportPdf: noop,
		onExportVideo: noop,
		onExportGif: noop,
		onSaveAsPptx: noop,
		onSaveAsPpsx: noop,
		onSaveAsPptm: noop,
		onSaveAsPpt: noop,
		onPrint: noop,
		onCopySlideAsImage: noop,
		onRunAccessibilityCheck: noop,
		onToggleShortcuts: noop,
		onToggleVersionHistory: noop,
		onOpenDocumentProperties: noop,
		onOpenPasswordProtection: noop,
		onOpenFontEmbedding: noop,
		onOpenDigitalSignatures: noop,
		hasMacros: false,
		canEdit: true,
		isOverflowMenuOpen: true,
		onSetOverflowMenuOpen: noop,
		...overrides,
	};
}

function render(customization: ViewerCustomization = {}, overrides = {}): string {
	return renderToStaticMarkup(
		<ViewerCustomizationContext.Provider value={resolveCustomization(customization)}>
			<OverflowMenu {...props(overrides)} />
		</ViewerCustomizationContext.Provider>,
	);
}

const EDITING = [
	'pptx.security.protectPresentation',
	'pptx.ribbon.embedFonts',
	'pptx.ribbon.versionHistory',
];

describe('overflowMenu gates', () => {
	it('offers the editing commands on an editable deck', () => {
		const html = render();
		for (const key of EDITING) {
			expect(html).toContain(key);
		}
		expect(html).toContain('pptx.file.copyImageTooltip');
	});

	it('leaves out the commands that change the file on a read-only deck', () => {
		for (const html of [
			render({}, { canEdit: false }),
			render({ capabilities: { edit: false } }),
		]) {
			for (const key of EDITING) {
				expect(html).not.toContain(key);
			}
			expect(html).toContain('pptx.ribbon.documentProperties');
			expect(html).toContain('pptx.viewer.digitalSignatures');
		}
	});

	it('drops the entries whose dialogs the host hid', () => {
		const html = render({ hiddenDialogs: ['passwordProtection', 'signatures'] });
		expect(html).not.toContain('pptx.security.protectPresentation');
		expect(html).not.toContain('pptx.viewer.digitalSignatures');
		expect(html).toContain('pptx.ribbon.embedFonts');
	});

	it('drops Copy Slide as Image when copying is off', () => {
		expect(render({ capabilities: { copy: false } })).not.toContain('pptx.file.copyImageTooltip');
	});
});
