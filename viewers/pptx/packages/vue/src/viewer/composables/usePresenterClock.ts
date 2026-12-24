/**
 * The presenter console's wall clock, elapsed timer and progress-bar reading.
 *
 * Lifted out of `PresenterView.vue` so the SFC holds no interval bookkeeping,
 * and so the 5-minute progress segment comes from shared
 * (`presenterTimerProgress`) instead of being re-derived per binding: the
 * segment length was inlined in React, re-derived in Vue and wrapped in a
 * helper in Angular, which is exactly how three consoles paced a talk slightly
 * differently.
 */
import { formatElapsed, formatTime, presenterElapsed, presenterTimerProgress } from 'ooxml-ui/pptx';
import type { PresenterTimerProgress, PresenterTimerState } from 'ooxml-ui/pptx';
import { computed, onBeforeUnmount, onMounted, ref } from 'vue';
import type { ComputedRef, Ref } from 'vue';

export interface PresenterClock {
	/** Current wall-clock time in ms, ticking once a second. */
	now: Ref<number>;
	/** Milliseconds on the timer, or since the show started (0 when it has not). */
	elapsed: ComputedRef<number>;
	/** `now` formatted for display. */
	clockText: ComputedRef<string>;
	/** `elapsed` formatted for display. */
	elapsedText: ComputedRef<string>;
	/** Progress-bar percent + zero-based segment for `elapsed`. */
	progress: ComputedRef<PresenterTimerProgress>;
}

/**
 * @param startTime - When the show started, for a host without a presenter session.
 * @param timer - The session's timer, which Pause and Reset drive; it wins over `startTime`.
 */
export function usePresenterClock(
	startTime: () => number | null,
	timer: () => PresenterTimerState | undefined = () => undefined,
): PresenterClock {
	const now = ref(Date.now());
	let clockId: ReturnType<typeof setInterval> | null = null;

	onMounted(() => {
		clockId = setInterval(() => {
			now.value = Date.now();
		}, 1000);
	});

	onBeforeUnmount(() => {
		if (clockId !== null) {
			clearInterval(clockId);
			clockId = null;
		}
	});

	const elapsed = computed(() => {
		const state = timer();
		if (state) {
			return presenterElapsed(state, now.value);
		}
		const start = startTime();
		return start === null ? 0 : now.value - start;
	});

	return {
		now,
		elapsed,
		clockText: computed(() => formatTime(new Date(now.value))),
		elapsedText: computed(() => formatElapsed(elapsed.value)),
		progress: computed(() => presenterTimerProgress(elapsed.value)),
	};
}
