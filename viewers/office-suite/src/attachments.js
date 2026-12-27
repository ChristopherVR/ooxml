import { workspaceUrl, workspaceId } from './product.js';
import { SuiteAttachmentStore } from 'ooxml-ui/suite';
import { documentDatabase } from './profile-state.js';

export const attachments = new SuiteAttachmentStore(`${documentDatabase()}-attachments`);
export const attachmentUrl = (id) => workspaceUrl('attachment', id);
export const localAttachmentId = (raw) => workspaceId(raw, 'attachment');
/** Opens the preview of an attachment, which loads when one is first opened. */
export const showAttachment = async (id) =>
	(await import('./attachment-preview.js')).showAttachmentFile(await attachments.get(id));
