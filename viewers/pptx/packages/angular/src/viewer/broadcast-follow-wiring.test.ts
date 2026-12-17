/**
 * A broadcast's viewer follows each move of the presenter through the shared
 * `createBroadcastFollower` (the rule itself is covered by the shared
 * `collaboration-broadcast-follow.test.ts`). Angular's own effect used to read
 * the slide count through `goTo`, so an edit that added a slide re-ran it and
 * pulled a viewer who had looked back to the presenter's slide although the
 * presenter had not moved, and it kept following the presenter while the
 * viewer followed a peer by hand.
 *
 * No TestBed in this package: the component source is checked as text.
 */
import { describe, expect, it } from 'vitest';

import { componentSource } from './component-source.test-support';

const source = componentSource(import.meta.dirname, 'power-point-viewer.component.ts');
const block = source.slice(
	source.indexOf('const broadcastFollower = createBroadcastFollower();'),
	source.indexOf('// Hand the export/print orchestrator'),
);

describe('broadcast follow wiring', () => {
	it('runs the shared follower', () => {
		expect(block).toContain('broadcastFollower.step({');
		expect(source).not.toContain('shouldAutoFollowBroadcaster');
	});

	it('stands down while the viewer follows a peer by hand', () => {
		expect(block).toContain('followingPeer: this.collab.followedClientId() !== null');
	});

	it('never re-runs for the viewer own navigation or the navigation it performs', () => {
		expect(block).toContain('currentSlide: untracked(() => this.activeSlideIndex())');
		expect(block).toContain('untracked(() => this.goTo(target))');
	});
});
