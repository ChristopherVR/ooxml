/**
 * The cloud places every pptx demo offers under File > Open: OneDrive, signed in through the
 * demo-only sign-in of `ooxml-demo-onedrive`. The viewer combines concurrent edits to a deck
 * itself and asks where they conflict; while a deck is open, it shows what others store as it arrives. A real host passes its own provider (docs/suite/onedrive-quickstart.md).
 */
import { createDemoOneDriveProvider } from 'ooxml-demo-onedrive';

export const demoFileProviders = [createDemoOneDriveProvider({ live: true })];
