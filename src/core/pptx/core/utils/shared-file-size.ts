/**
 * What a file inserted into a slide costs in a shared session, where all files together have to stay
 * within a budget (`editor/render/collaboration-media`).
 */

/** Whether a `data:` URL holds sound or video. A session keeps those as bytes, beside the slides. */
export const isClipUrl = (url: string): boolean => /^data:(?:audio|video)\//iu.test(url);

/** Characters a session has to keep for `url`: the bytes of a clip, the text of anything else. */
export const sharedFileSize = (url: string): number =>
	isClipUrl(url) ? Math.ceil(((url.length - url.indexOf(',') - 1) * 3) / 4) : url.length;
