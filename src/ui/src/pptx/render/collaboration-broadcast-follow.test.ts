import { describe, expect, it } from 'vitest';

import {
	broadcastFollowSlide,
	createBroadcastFollower,
	shouldAutoFollowBroadcaster,
} from './collaboration-broadcast-follow';

describe('shouldAutoFollowBroadcaster', () => {
	it('a viewer auto-follows the owner broadcaster', () => {
		expect(
			shouldAutoFollowBroadcaster({ localRole: 'viewer', broadcasterRole: 'owner' }),
		).toBeTruthy();
	});

	it('a collaborator does NOT auto-follow the owner', () => {
		expect(
			shouldAutoFollowBroadcaster({ localRole: 'collaborator', broadcasterRole: 'owner' }),
		).toBeFalsy();
	});

	it('the owner does NOT auto-follow itself', () => {
		expect(
			shouldAutoFollowBroadcaster({ localRole: 'owner', broadcasterRole: 'owner' }),
		).toBeFalsy();
	});

	it('a viewer does NOT follow a non-owner (collaborator) peer', () => {
		expect(
			shouldAutoFollowBroadcaster({ localRole: 'viewer', broadcasterRole: 'collaborator' }),
		).toBeFalsy();
	});

	it('an undefined local role never auto-follows', () => {
		expect(
			shouldAutoFollowBroadcaster({ localRole: undefined, broadcasterRole: 'owner' }),
		).toBeFalsy();
	});
});

describe('broadcastFollowSlide', () => {
	const peers = [
		{ role: 'viewer' as const, activeSlideIndex: 0 },
		{ role: 'owner' as const, activeSlideIndex: 2 },
	];

	it('is the owner slide for a local viewer', () => {
		expect(broadcastFollowSlide({ localRole: 'viewer', peers, slideCount: 5 })).toBe(2);
	});

	it('is null for anyone but a viewer, and without an owner', () => {
		expect(broadcastFollowSlide({ localRole: 'collaborator', peers, slideCount: 5 })).toBeNull();
		expect(broadcastFollowSlide({ localRole: undefined, peers, slideCount: 5 })).toBeNull();
		expect(
			broadcastFollowSlide({ localRole: 'viewer', peers: peers.slice(0, 1), slideCount: 5 }),
		).toBeNull();
	});

	it('is null while the local deck does not have the owner slide yet', () => {
		expect(broadcastFollowSlide({ localRole: 'viewer', peers, slideCount: 1 })).toBeNull();
	});
});

describe('createBroadcastFollower', () => {
	const owner = (slide: number) => [
		{ role: 'collaborator' as const, activeSlideIndex: 4 },
		{ role: 'owner' as const, activeSlideIndex: slide },
	];
	const input = (slide: number, currentSlide: number, extra = {}) => ({
		localRole: 'viewer' as const,
		peers: owner(slide),
		slideCount: 6,
		followingPeer: false,
		currentSlide,
		...extra,
	});

	it('moves the viewer each time the presenter changes slide', () => {
		const follower = createBroadcastFollower();
		expect(follower.step(input(1, 0))).toBe(1);
		expect(follower.step(input(2, 1))).toBe(2);
	});

	it('lets the viewer look back until the presenter moves', () => {
		const follower = createBroadcastFollower();
		expect(follower.step(input(3, 0))).toBe(3);
		// The viewer went back to slide 1; a peer's cursor or an edit that changes
		// the slide count re-runs the step without pulling them back.
		expect(follower.step(input(3, 1))).toBeNull();
		expect(follower.step(input(3, 1, { slideCount: 7 }))).toBeNull();
		// The presenter moves on: the viewer goes with them.
		expect(follower.step(input(4, 1))).toBe(4);
	});

	it('stands down while the viewer follows a peer by hand, and rejoins on Stop', () => {
		const follower = createBroadcastFollower();
		expect(follower.step(input(2, 0))).toBe(2);
		expect(follower.step(input(3, 4, { followingPeer: true }))).toBeNull();
		expect(follower.step(input(3, 4))).toBe(3);
	});

	it('lands on the presenter slide once the deck arrives', () => {
		const follower = createBroadcastFollower();
		expect(follower.step(input(3, 0, { slideCount: 0 }))).toBeNull();
		expect(follower.step(input(3, 0))).toBe(3);
	});

	it('never moves a collaborator', () => {
		const follower = createBroadcastFollower();
		expect(follower.step(input(3, 0, { localRole: 'collaborator' }))).toBeNull();
	});
});
