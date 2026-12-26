/**
 * What a host decides about Designer: whether it is offered at all, and a service of its own that
 * adds ideas. The viewer has none and asks none; the built-in rules run on the device.
 *
 * @module pptx/designer/host
 */
import type { DesignBox, DesignPlan } from './types';

/** An element as a provider gets it: where it is and what it says, never a picture's content. */
export interface DesignIdeasElement extends DesignBox {
	/** What a plan's placements name it by. */
	id: string;
	kind: 'title' | 'text' | 'picture' | 'object' | 'fixed';
	/** The paragraphs of a title or a text. */
	text?: readonly string[];
	altText?: string;
}

export interface DesignIdeasRequest {
	/** The slide's size; every length is in these pixels. */
	width: number;
	height: number;
	elements: readonly DesignIdeasElement[];
	/** The theme's colours by scheme name (`accent1`), as `#RRGGBB`. */
	themeColors: Readonly<Record<string, string>>;
	/** The language of the viewer (BCP 47). */
	language: string;
}

/** Ideas from a service the host runs or chooses. */
export interface DesignIdeasProvider {
	/** Shown in the pane, so that the person knows who gets the slide's text. */
	name: string;
	/**
	 * Called for the slide on screen while the Designer pane is open, once its content rests. The
	 * plans are checked like the built-in ones: one that would clip, cover or crop content, or names
	 * an element that is not there, is left out.
	 */
	suggest(
		request: DesignIdeasRequest,
		options: { signal: AbortSignal },
	): Promise<readonly DesignPlan[]>;
}

export interface DesignerOptions {
	/** `false` removes Design Ideas and its pane. Default `true`. */
	enabled?: boolean;
	provider?: DesignIdeasProvider;
	/** Offer only the provider's ideas. */
	hasOnlyProviderIdeas?: boolean;
}
