import { useEffect, useLayoutEffect } from 'react';

/**
 * `useLayoutEffect` in the browser, `useEffect` on the server (where layout effects never run
 * and React 18 warns about them).
 *
 * Use it for a listener or focus move that must be in place the moment its element is painted.
 * A passive effect runs after paint when the update did not come from a discrete React event
 * (a ribbon custom event, for example), and an input event can be handled before it: an Escape
 * pressed as soon as a dialog appears then reaches no handler.
 */
export const useIsomorphicLayoutEffect =
	typeof window === 'undefined' ? useEffect : useLayoutEffect;
