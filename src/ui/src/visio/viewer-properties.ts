/**
 * The binding contract of `<visio-viewer>` as `ooxml-ui/visio` exports it: the DOM-free contract of
 * `ooxml-core/visio/ui` plus package `limits` and `fonts`, the host font files whose entries
 * (`HostFont`, possibly a `FontFace`) are browser objects the core never sees. Every binding reads
 * `propertyKeys` and `ViewerProperties` from here.
 *
 * @module visio/viewer-properties
 */
import {
	propertyKeys as corePropertyKeys,
	type ViewerCallbacks,
	type ViewerProperties as CoreViewerProperties,
} from 'ooxml-core/visio/ui';
import type { HostFontsOption } from '../fonts/host-fonts';
import type { VisioPackageLimits } from 'ooxml-core/visio';

export interface ViewerProperties extends CoreViewerProperties {
	/** Package limits for subsequent drawing loads. */
	limits?: Partial<VisioPackageLimits> | undefined;
	/**
	 * Font files the host supplies (`{ family, data, bold?, italic? }` bytes, `{ family, src }` URLs
	 * the host serves, or ready `FontFace`s). They are registered before a loaded drawing's text
	 * is first measured and painted, used by printing, and the byte entries are embedded by
	 * File > Export > PDF. `null` or an empty array removes them.
	 */
	fonts: HostFontsOption;
}
export interface ViewerOptions extends Partial<ViewerProperties> {
	events?: ViewerCallbacks;
}
/** `fonts` comes first, so its faces start loading before a `document` is set. */
export const propertyKeys = [
	'fonts',
	'limits',
	...corePropertyKeys,
] as const satisfies readonly (keyof ViewerProperties)[];
