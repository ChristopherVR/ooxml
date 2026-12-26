import { createCommentReadStore } from 'ooxml-ui/suite';

const profiles = new Map();

/** Which PowerPoint comments a profile has read, kept on this device (see PRIVACY.md). */
export function commentReadState(profile) {
	if (!profiles.has(profile)) {
		profiles.set(profile, createCommentReadStore(`ooxml-suite-comment-read-${profile}`));
	}
	return profiles.get(profile);
}
