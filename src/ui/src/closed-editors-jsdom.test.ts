// @vitest-environment jsdom
// @vitest-fresh-modules (one worker of its own: the `*-isolated` projects expose `gc`)
import { closedEditorTests } from './closed-editors.fixtures';

closedEditorTests();
