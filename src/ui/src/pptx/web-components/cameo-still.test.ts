// @vitest-environment jsdom
import { afterEach, expect, it } from 'vitest';
import { definePptxCameoStill } from './cameo-still';
import { setCameoPicture } from './cameo-stills';

definePptxCameoStill(customElements);
afterEach(() => document.body.replaceChildren());

function viewer() {
	const root = document.createElement('div');
	root.setAttribute('data-pptx-editor-chrome', '');
	document.body.append(root);
	return root;
}

function still(root: Element, id = 'cam') {
	const element = document.createElement('pptx-ui-cameo-still');
	element.setAttribute('cameo-id', id);
	root.append(element);
	return { element, src: () => element.shadowRoot!.querySelector('img')?.getAttribute('src') };
}

it('follows the last picture of its own Cameo, also when it is added later', () => {
	const root = viewer();
	const first = still(root);
	const other = still(root, 'other');
	expect(first.src()).toBeUndefined();
	setCameoPicture(root, 'cam', 'data:one');
	expect(first.src()).toBe('data:one');
	expect(other.src()).toBeUndefined();
	expect(still(root).src()).toBe('data:one');
	setCameoPicture(root, 'cam', undefined);
	expect(first.src()).toBeUndefined();
});

it('shows nothing of another viewer on the page with the same ids', () => {
	const [one, two] = [viewer(), viewer()];
	const second = still(two);
	setCameoPicture(one, 'cam', 'data:one');
	expect(second.src()).toBeUndefined();
});

it('is left out of pictures and PDFs of the slide', () => {
	expect(still(viewer()).element.getAttribute('data-export-ignore')).toBe('true');
});
