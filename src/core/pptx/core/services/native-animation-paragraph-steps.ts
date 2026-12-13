/**
 * Read a by-paragraph build back as one animation.
 *
 * PowerPoint writes a by-paragraph build as one effect per paragraph step,
 * each aimed at its paragraphs through `p:txEl/p:pRg`, so the parsed native
 * list holds one entry per step. PowerPoint's Animation Pane still lists the
 * build as one effect, and so should ours.
 *
 * @module services/native-animation-paragraph-steps
 */
import type { PptxNativeAnimation } from '../types';

/** True when `step` continues the paragraph build `first` opened, after `previous`. */
function continuesBuild(
	first: PptxNativeAnimation,
	previous: PptxNativeAnimation,
	step: PptxNativeAnimation,
): boolean {
	return (
		first.textTarget?.type === 'pRg' &&
		previous.textTarget?.type === 'pRg' &&
		step.textTarget?.type === 'pRg' &&
		step.targetId === first.targetId &&
		step.presetClass === first.presetClass &&
		step.presetId === first.presetId &&
		step.presetSubtype === first.presetSubtype &&
		step.groupId === first.groupId &&
		step.textTarget.start >= previous.textTarget.end
	);
}

/** One animation as the Animation Pane lists it: a whole effect, or every step of a paragraph build. */
export interface NativeAnimationBuild {
	/** The first effect, which stands for the build. */
	first: PptxNativeAnimation;
	/** Every effect of the build in document order (just `first` for a whole-shape effect). */
	steps: PptxNativeAnimation[];
}

/**
 * Collapse runs of paragraph steps of one build into a single entry. A run is
 * consecutive effects on the same shape with the same preset, subtype and
 * build group, each aimed at later paragraphs than the first.
 */
export function groupParagraphBuildSteps(
	effects: readonly PptxNativeAnimation[],
): NativeAnimationBuild[] {
	const builds: NativeAnimationBuild[] = [];
	for (const effect of effects) {
		const last = builds[builds.length - 1];
		if (last && continuesBuild(last.first, last.steps[last.steps.length - 1]!, effect)) {
			last.steps.push(effect);
			continue;
		}
		builds.push({ first: effect, steps: [effect] });
	}
	return builds;
}
