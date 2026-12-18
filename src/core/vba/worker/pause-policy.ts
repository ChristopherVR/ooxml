/**
 * Decides whether a pause the interpreter reports reaches the user. A breakpoint whose condition
 * is False goes on without one; a condition with an error pauses and says why. Going on must not
 * lose a step in progress: the interpreter forgets a step when it is told to continue, so the
 * deepest frame that step may stop in is remembered here.
 */
import type {
	VbaBreakpoint,
	VbaDebugCommand,
	VbaDebugFrame,
	VbaDebugPause,
	VbaEvaluationError,
	VbaSourceLine,
} from '../run/debug';

type Test = (condition: string, frame: VbaDebugFrame) => Promise<boolean | VbaEvaluationError>;

const keyOf = ({ module, line }: VbaSourceLine) => `${module.toLowerCase()}:${line}`;

export class PausePolicy {
	readonly #conditions = new Map<string, string>();
	/** Deepest stack the last step may stop in; -1 without a step. */
	#step = -1;

	constructor(
		points: readonly VbaBreakpoint[],
		readonly test: Test,
	) {
		const always = new Set(points.filter((p) => !p.condition).map(keyOf));
		for (const point of points)
			if (point.condition && !always.has(keyOf(point)))
				this.#conditions.set(keyOf(point), point.condition);
	}

	/** The pause to show, or the command that goes on without one. */
	async decide(pause: VbaDebugPause): Promise<VbaDebugPause | VbaDebugCommand> {
		const frame = pause.stack[0]!;
		// The snapshot holds 32 frames, so a deeper stack pauses rather than risk missing the step.
		const beyondStep = !pause.stackTruncated && pause.stack.length > this.#step;
		// Left over from going on inside a call the step passes over.
		if (pause.reason === 'step' && beyondStep) return 'stepOut';
		if (pause.reason !== 'breakpoint') return pause;
		const condition = this.#conditions.get(keyOf(pause.deferredFrom ?? frame));
		if (!condition) return pause;
		// A synchronous property has returned by now, and its variables are gone.
		const result = pause.deferredFrom
			? { reason: 'frame' as const }
			: await this.test(condition, frame);
		if (result === true) return pause;
		if (result !== false) return { ...pause, conditionError: result };
		if (this.#step < 0) return 'continue';
		return beyondStep ? 'stepOut' : { ...pause, reason: 'step' };
	}

	/** Remembers what the user chose for a pause that was shown. */
	resume(command: VbaDebugCommand, pause: VbaDebugPause): VbaDebugCommand {
		const depth = pause.stack.length;
		if (command === 'stepInto') this.#step = Infinity;
		else if (command === 'stepOver') this.#step = depth;
		// A truncated snapshot hides at least the caller, so stepping out may stop at its full depth.
		else this.#step = command === 'stepOut' ? depth - (pause.stackTruncated ? 0 : 1) : -1;
		return command;
	}
}
