/**
 * Captures that borrow the slide on screen (React and Angular show each slide on the live stage).
 * Prints that overlap share one of these, so that captures never run at the same time and the last
 * print to end brings back the slide the person was on, unless they moved on meanwhile.
 */
export interface StageVisits {
	/** The slide the person is on, also while a capture shows another one. */
	current(): number;
	/** Shows and captures `slideIndex` with `take`, after the capture before it. */
	visit<T>(slideIndex: number, take: () => Promise<T>): Promise<T>;
	/** Runs a print; the slide is restored when no other one runs any more. */
	during<T>(job: () => Promise<T>): Promise<T>;
}

export function createStageVisits(
	getActive: () => number,
	setActive: (slideIndex: number) => void,
): StageVisits {
	let jobs = 0;
	let home = 0;
	let shown: number | undefined;
	let last: Promise<unknown> = Promise.resolve();
	const current = () => (shown !== undefined && getActive() === shown ? home : getActive());
	return {
		current,
		visit(slideIndex, take) {
			const visit = last.then(() => {
				home = current();
				shown = slideIndex;
				return take();
			});
			last = visit.catch(() => {});
			return visit;
		},
		async during(job) {
			jobs += 1;
			try {
				return await job();
			} finally {
				jobs -= 1;
				if (jobs === 0 && shown !== undefined) {
					if (getActive() === shown) setActive(home);
					shown = undefined;
				}
			}
		},
	};
}
