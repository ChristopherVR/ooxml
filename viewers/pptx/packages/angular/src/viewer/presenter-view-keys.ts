/**
 * presenter-view-keys.ts: the keys of a slide show in Presenter View.
 *
 * Presenter View takes the place of the show overlay, whose input controller maps them, so the
 * same map runs here on what Presenter View has: the snapshot and the slide list.
 */
import {
	createPresentationKeyBuffer,
	eventOwnsSpaceKey,
	firstShowSlideIndex,
	isEditorTextInputTarget,
	isKeyOwnedByControl,
	lastShowSlideIndex,
	mapPresentationKey,
	presenterKeyPatch,
} from 'ooxml-ui/pptx';
import type { PresentationSnapshot } from 'ooxml-ui/pptx';

export interface PresenterViewKeysDeps {
	snapshot(): PresentationSnapshot;
	update(patch: Partial<PresentationSnapshot>): void;
	slideCount(): number;
	activeSlideIndex(): number;
	/** The slides of the running show, in its order. */
	showIndexes(): readonly number[];
	/** To the next or previous slide of the show. */
	move(direction: 1 | -1): void;
	goTo(index: number): void;
	slideListOpen(): boolean;
	setSlideListOpen(isOpen: boolean): void;
	toggleSubtitles(): void;
	end(): void;
}

/** Whether the focused control needs this key: text is typed in it, or Enter and Space press it. */
function isForControl(event: KeyboardEvent): boolean {
	const isPress = event.key === 'Enter' || event.key === ' ';
	return (
		isKeyOwnedByControl(event) ||
		(event.key !== 'Escape' && isEditorTextInputTarget(event.target)) ||
		(isPress && eventOwnsSpaceKey(event))
	);
}

/** Answers with the key handler for as long as the viewer lives. */
export function createPresenterViewKeys(
	deps: PresenterViewKeysDeps,
): (event: KeyboardEvent) => void {
	const buffer = createPresentationKeyBuffer();
	const goTo = (index: number | undefined): void => {
		if (index !== undefined && index >= 0 && index < deps.slideCount()) {
			deps.goTo(index);
		}
	};

	return (event) => {
		if (isForControl(event)) {
			return;
		}
		const mapped = mapPresentationKey(event, buffer);
		if (mapped.action === 'none') {
			return;
		}
		event.preventDefault();
		const patch = presenterKeyPatch(mapped, deps.snapshot(), deps.activeSlideIndex());
		if (patch) {
			deps.update(patch);
			return;
		}
		switch (mapped.action) {
			case 'next':
				deps.move(1);
				break;
			case 'previous':
				deps.move(-1);
				break;
			case 'first':
				goTo(firstShowSlideIndex(deps.showIndexes()));
				break;
			case 'last':
				goTo(lastShowSlideIndex(deps.showIndexes()));
				break;
			case 'goto':
				goTo(mapped.slideNumber - 1);
				break;
			case 'end':
				if (deps.slideListOpen()) {
					deps.setSlideListOpen(false);
				} else {
					deps.end();
				}
				break;
			case 'showAllSlides':
				deps.setSlideListOpen(true);
				break;
			case 'toggleSubtitles':
				deps.toggleSubtitles();
				break;
			// Presenter View has no toolbar to hide and runs no timed advance; a pending slide
			// number and the menu key are only kept from the browser.
			default:
		}
	};
}
