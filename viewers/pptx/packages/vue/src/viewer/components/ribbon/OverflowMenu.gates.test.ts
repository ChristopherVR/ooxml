/**
 * #1134 / #1135: the "More options" menu leaves out what the host's
 * customisation and a read-only deck do not allow, through the shared
 * `isOverflowMenuEntryAvailable`.
 */
import { mount } from '@vue/test-utils';
import { resolveCustomization } from 'ooxml-ui/pptx';
import type { ViewerCustomization } from 'ooxml-ui/pptx';
import { describe, expect, it } from 'vitest';
import { shallowRef } from 'vue';

import { ViewerCustomizationKey } from '../../composables/useViewerCustomization';
import OverflowMenu from './OverflowMenu.vue';
import { createRibbonPropsFixture } from './ribbon-props-fixture';

function labels(customization: ViewerCustomization = {}, canEdit = true): string[] {
	const wrapper = mount(OverflowMenu, {
		props: createRibbonPropsFixture({ canEdit, isOverflowMenuOpen: true }),
		global: {
			provide: {
				[ViewerCustomizationKey as symbol]: shallowRef(resolveCustomization(customization)),
			},
		},
	});
	const items = wrapper.findAll('button').map((button) => button.text());
	wrapper.unmount();
	return items;
}

const EDITING = ['Protect Presentation', 'Embed Fonts', 'Version History'];

describe('overflow menu gates', () => {
	it('offers the editing commands on an editable deck', () => {
		expect(labels()).toStrictEqual(expect.arrayContaining([...EDITING, 'Copy Slide as Image']));
	});

	it('leaves out the commands that change the file on a read-only deck', () => {
		for (const items of [labels({}, false), labels({ capabilities: { edit: false } })]) {
			for (const label of EDITING) {
				expect(items).not.toContain(label);
			}
			expect(items).toContain('Document Properties');
			expect(items).toContain('Digital Signatures');
		}
	});

	it('drops the entries whose dialogs the host hid', () => {
		const items = labels({ hiddenDialogs: ['passwordProtection', 'signatures'] });
		expect(items).not.toContain('Protect Presentation');
		expect(items).not.toContain('Digital Signatures');
		expect(items).toContain('Embed Fonts');
	});

	it('drops Copy Slide as Image when copying is off', () => {
		expect(labels({ capabilities: { copy: false } })).not.toContain('Copy Slide as Image');
	});
});
