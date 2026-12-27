import { createDocument, saveDocx } from '../docx/index';

export const newDocument = (): Promise<Uint8Array> => saveDocx(createDocument());
