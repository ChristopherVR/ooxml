# VBA projects and running macros

Three entries of `ooxml-core` and one of `ooxml-ui` hold everything a product needs for the macros
of an Office file. None is in the root entry or in a product entry; a product loads them when a
file has a VBA project.

| Entry                          | What it is                                                                               |
| ------------------------------ | ---------------------------------------------------------------------------------------- |
| `ooxml-core/opc/vba`           | Where a package's project is, whether to trust it, and replacing, adding or removing it. |
| `ooxml-core/vba`               | The project model: modules, references, protection, macros and the VBA editor's edits.   |
| `ooxml-core/vba/run`           | The page's side of running macros: the message protocol, host objects and `VbaRunner`.   |
| `ooxml-core/vba/worker`        | The macro Worker: the VBA interpreter and the protocol, nothing else.                    |
| `ooxml-core/vba/worker-source` | The same Worker as the text of one classic script (`VBA_WORKER_SOURCE`).                 |
| `ooxml-ui/vba/host`            | The browser part: a sandboxed frame that starts the Worker, and the channel to it.       |

```mermaid
flowchart LR
	file[".xlsm / .docm / .pptm / .vsdm"] -->|readVbaProject| model[VbaProjectModel]
	model -->|edits| model
	model -->|saveVbaProject| file
	model -->|runnableModules| runner[VbaRunner]
	runner <-->|protocol v1| frame["sandboxed frame (opaque origin)"]
	frame --> worker["Worker: VBA interpreter"]
	runner <--> host["product: host objects, MsgBox, Immediate"]
```

## The project model (`ooxml-core/vba`)

```ts
import { readVbaProject, saveVbaProject } from 'ooxml-core/vba';

const read = await readVbaProject(bytes);
if (read.status === 'ok') {
	const { project } = read;
	project.macros(); // what Developer > Macros lists: [{ name, qualifiedName, module, procedure }]
	project.setModuleCode('Module1', 'Sub Hello()\r\n    MsgBox "Hi"\r\nEnd Sub');
	project.addModule('class', { name: 'Counter' });
	const { bytes: saved, notices } = await saveVbaProject(bytes, project);
}
```

- `readVbaProject` reads only a project the package trusts (`inspectVbaPackage`: the file type
  declares macros and one project is related from the main part). It returns `none`,
  `untrusted` (with the reason; the project is never parsed), `unreadable` (`malformed` or
  `limit-exceeded`) or `ok`. `readVbaProjectBin` reads a `vbaProject.bin` on its own.
- Modules are `standard`, `class`, `document` (`ThisWorkbook`, `Sheet1`, `ThisDocument`) or
  `form`. Each has its code without the `Attribute` header, the header's attributes, and whether
  it is read-only.
- Edits follow the VBA editor: `addModule` (standard or class), `renameModule` and `removeModule`
  (not document modules: their names follow the sheet or document), `setModuleCode` (the header
  is kept; code may not set `VB_Name`). Names are checked as VBA checks them (letters, digits and
  `_`, a letter first, at most 31 characters, no reserved word, no clash with another module, the
  project or a referenced library such as `VBA`, `Excel` or `Office`). Text that the project's
  code page cannot store is refused (`unencodable-text`).
- A locked project (locked for viewing, or password protected) shows no module and takes no edit;
  `macros()` still lists its macros and `runnableModules()` still gives its source to run, as in
  Office. The password is never asked for or checked.
- `saveVbaProject` writes a changed project through `setVbaProjectInPackage`: the trust rule is
  kept, a changed project drops the signatures it invalidates (notice `signatures-removed`), and
  Word's `vbaData.xml` is kept. A changed project is saved with a version-independent
  `_VBA_PROJECT`, so Office compiles the source again; an unchanged one leaves the file as it was.

Every byte is untrusted. `VbaModelLimits` bounds the part (64 MiB), each decompressed stream
(4 MiB), the whole decompressed project (32 MiB), modules and references (1024 each), one dir
record (64 KiB), the storage walk (8192 entries) and the source an edit may produce (2 MiB a
module, 16 MiB in all). The security corpus (`cases/vba-model.ts`) holds a decompression bomb, an
oversized dir record and an inflated module count.

`src/core/scripts/vba-model-acceptance.ps1` edits the committed fixtures through the model and
opens them in Excel, Word, PowerPoint and Visio through COM: the edited code is there, and the
macros run in Excel, Word and PowerPoint (Visio prompts before it runs a macro, so there only the
code is compared).

## Running macros

Macros run in a Worker with the VBA interpreter (`vba-interpreter`, inlined): source is parsed and
interpreted, never turned into JavaScript, and there is no `eval`. The page drives it with
`VbaRunner`:

```ts
import { VbaHostObjects, VbaRunner } from 'ooxml-core/vba/run';
import { createVbaSandboxChannel } from 'ooxml-ui/vba/host';

const objects = new VbaHostObjects();
objects.defineClass({ name: 'Application', members: [{ name: 'Name', get: true }] });
const app = objects.add('Application', { get: () => ({ t: 'string', v: 'Microsoft Excel' }) });

const runner = new VbaRunner({
	start: () => createVbaSandboxChannel(),
	objects,
	ui: { msgBox: (prompt, buttons, title, signal) => 1, inputBox: () => null },
	debug: (text) => immediateWindow.append(text),
});
await runner.load({
	modules: project.runnableModules(),
	globals: [{ name: 'Application', object: app }],
});
const result = await runner.run('Module1.Hello'); // { status: 'completed', ok: true, value }
```

### Debugging a run

Supply `onPause(snapshot, signal)` when creating a `VbaRunner`, then check
`loaded.debugger` on the load result. The third argument to `run` enables
debugging for that invocation and its nested calls.

```ts
await runner.run('Module1.Hello', [], {
	breakOnEntry: true,
	breakpoints: [{ module: 'Module1', line: 12 }],
});
```

Use the one-based lines of the source sent to the Worker, including any hidden
module attributes. A breakpoint stops before the statement. `runner.pause()`
requests a break on the next statement of the active debugging run. `Stop`
and failed `Debug.Assert` checks also pause. A synchronous initializer or
property may have to wait until the next resumable statement. In that case
`deferredFrom` records the original location.

Add `condition: 'i = 10'` to a breakpoint to pause only when the expression is True, as
`If` reads it. The Worker checks it as it evaluates a watch (below), without asking the page,
and its time counts toward `maxMillis`. An error in the condition pauses with
`conditionError`. A False condition does not end a step in progress. Past 32 frames the
debugger cannot tell how deep a step is, so it may pause early rather than miss it.

The callback returns `continue`, `stepInto`, `stepOver`, `stepOut` or `stop`,
or a promise for one of these commands. The signal aborts when the session
ends. Up to 32 frames show the next statement first and up to 32 scalar
locals per frame. Strings are limited to 256 code units. The snapshot marks
truncated strings and lists. Wide numbers arrive as decimal text and Date
as a serial. Inspecting a snapshot cannot invoke properties or change variables.
Ordinary calls without a third argument keep their existing behavior.

While the run is paused, `runner.evaluate(['n + 1', 'Len(text)'], frame)` evaluates
expressions in a frame of the stack (0 is the innermost) when the load result has
`evaluate`. Each answer is a `value` in the form of a local, or an `error` with a
`reason`: `syntax`, `name`, `runtime`, `limit`, `type` or, from `runner.print`, `statement`. The interpreter has no hook for
running code in a paused frame, so the Worker compiles each expression into a program of
its own, with copies of the frame's scalars as arguments. That program has no project
procedures, host objects or dialogs. A request holds at most 64 expressions of 8,192
characters and computes for at most one second; `graceMillis` later the page stops the
Worker. The answer is undefined once the run goes on.

#### What the debugger cannot do

The Worker answers from a frozen copy of each frame's scalar variables. Object, array and record
variables, module variables and `Me` are left out of that copy, and a call into the program made
during a pause waits for the paused run to end. So the debugger can neither change a variable nor
look inside an object or array.

Since 0.2.106 `vba-interpreter` also hands `onPause` an inspector of the paused run, which the
Worker does not use yet:

- `variables(frame)` lists every variable of a frame with the first members of its containers. It
  runs no code.
- `evaluate(expression, frame)` reads an expression in the scope of the frame. It can call the
  program and the host, a `Property Get` included, within the limits of the paused run. Watches
  could then read module variables, objects and arrays.
- `assign(statement, frame)` runs one assignment in the scope of the frame and reports the VBA
  error if it fails.

### The protocol

Messages are plain structured-cloneable objects (version `VBA_RUN_PROTOCOL`, 1). The page sends
`load`, `run`, `event` (a document module's handler, `Workbook_Open`), `immediate`, `reset`,
`break`, `evaluate`, `cancel` and `reply`. The Worker sends `ready`, `loaded` (diagnostics and procedures), `result`,
`host` (a member call on a host object), `ui` (dialogs, forms or debugger), `evaluated` (answers to `evaluate`), `debug` (Debug.Print) and
`fault`. Values cross as tagged wire values (`{ t: 'long', v: 42 }`, `{ t: 'object', id, class }`,
arrays with their bounds).

Each side checks every message before it acts on it (`parsePageMessage`, `parseWorkerMessage`):
its shape, names (VBA identifiers), numbers in their type's range, nesting (8 levels of arrays),
total values (one million) and text (16 MiB a message, 2 MiB a module). A malformed message from
the Worker stops it; one from the page is answered with `fault`.

### Host objects

A product exposes its object model through `VbaHostObjects`: it declares classes (the members a
macro may reach, and how: get, let, set, call, with parameter names and the default member) and
adds objects, each with a handler. The Worker only sees ids and the declared surface. A member
the class does not declare fails in the Worker with error 438, and the page checks every request
against the class again before the handler runs, so a compromised Worker reaches nothing else.
A handler throws `VbaHostError(number, description)` to raise a VBA error; any other exception
reaches the macro as 440 (Automation error) without its message. Objects a macro makes (class
instances, `Collection`) and user-defined types cannot be passed to the product (error 445).

Named arguments passed `ByRef` between VBA classes and modules can update their caller.
Host handlers still receive values. To preserve an odd byte in a VBA string when returning
an array or a dictionary's items, keep the whole wire value, including `tailByte` when it
is zero. Binary dictionary keys can differ only in this last byte. `LSet` and `RSet`
replace whole characters and preserve the destination's odd byte.

### Limits

`VbaRunLimits` (the defaults in `DEFAULT_VBA_RUN_LIMITS`):

| Limit           | Default   | Enforced by                                                                     |
| --------------- | --------- | ------------------------------------------------------------------------------- |
| `maxSteps`      | 1 billion | the interpreter (`limit`)                                                       |
| `maxMillis`     | 30 s      | the Worker counts compute time, excluding dialogs and debugger waits            |
| `maxWallMillis` | 30 min    | the interpreter and a separate page deadline, including dialogs and pauses      |
| `maxCallDepth`  | 1000      | the interpreter (error 28, Out of stack space)                                  |
| `graceMillis`   | 2 s       | the page: past `maxMillis` by this, or this after a cancel, it stops the Worker |
| `maxDebugChars` | 1 MiB     | the Worker: Debug.Print text past it is dropped with a note                     |

`cancel()` asks the Worker to stop (the macro ends with `cancel`, as Ctrl+Break ends it in
Office). The page's deadline is the backstop for a Worker that does not answer: the runner stops
it (removing its frame), the run ends as `stopped`, and the next run starts a new Worker and
loads the program again, so module variables start over, as after `End`.

### The sandbox (`ooxml-ui/vba/host`)

`createVbaSandboxChannel` adds a hidden `<iframe sandbox="allow-scripts">` whose `srcdoc` holds
one bootstrap script and its own Content Security Policy:

```
default-src 'none'; script-src 'sha256-…'; worker-src blob:; connect-src 'none'; …
```

The frame has an opaque origin, so it cannot reach the page's DOM, cookies or storage. The page
posts it the Worker script text with two `MessagePort`s; the bootstrap starts the Worker from a
`blob:` URL and hands it the first port, over which the page and the Worker then talk; Worker
errors come back over the second. `connect-src 'none'` covers the Worker too, so `fetch`,
WebSocket and imports are refused, and the interpreter is given no files, environment or COM
classes: `Shell`, `Declare`, `Open`, `Kill`, `SaveSetting` raise 445 and `CreateObject` of
anything but the in-memory `Scripting.Dictionary` and `VBScript.RegExp` raises 429. Stopping the
channel removes the frame, which ends the Worker whatever it is doing.

A `srcdoc` frame inherits the page's policy, so the page must allow the bootstrap script by hash
(`VBA_SANDBOX_SCRIPT_HASH`) and `blob:` Workers. The site and desktop policies do
(`scripts/checks/csp.mjs`); a host with its own policy adds both. `src/ui/scripts/vba-sandbox-check.mjs`
runs the sandbox in Chromium under the site's policy: a macro with host objects and dialogs, a
runaway macro stopped by the deadline, and a Worker refused the network.

### Immediate window

`runner.immediate(code)` accepts statements and prints values with `?expr`. A single direct
call to an unambiguous public Sub or Function in a standard module can use the loaded
program, including module and Static variables from earlier runs. Arguments must be
positional literals. For example, after running a macro that changes `Public Count As Long`,
enter `?Count` to see the value or `Count = 0` to reset it.

The worker makes up to 256 explicitly typed public scalars available this way. Its temporary
accessor is excluded from the macro list and saved file. Reset clears the running program's
state. Multiple statements, compound expressions, private variables and other unsupported
forms still use a fresh copy of the program. They can still edit the open document through
the same host. Declarations and code that leaves the procedure are refused.

In the editor, Enter runs the input, and Shift+Enter or Ctrl+Enter adds a line. While a macro
is paused, the window prints values from the procedure selected in **Call stack**, for example
`?count * 2; Len(name)`, over one line or several. It reads what a
[watch](#stepping-through-a-macro) can. Other statements are refused there, since they would
change a copy of the variables and not the paused macro. Hosts call
`runner.print(code, frame)` for this. Its text arrives through `debug`, and its answer
holds an `error` if a line failed; an earlier line may already have printed.

## VBA in the editors

Open a macro-enabled document to see the trust bar. Use Alt+F8 to list macros and Alt+F11 to
open the VBA editor. Both windows show the security warning and its Enable Content button.
When consent is required, Run Sub and F5 bring focus to that button. After enabling content,
use Run Sub or F5 again to run the procedure at the caret. Choose Details to see which open
handlers run when you enable content. Consent applies to the current document session.
Untrusted packages show a warning without an Enable Content button. Embedded editors can set
the `disable-macros` attribute, or mark a file as from the internet with
`customization.activeContent.fileOrigin`, which shows the red bar without that button (see
[Macros and controls in files](embedding.md#macros-and-controls-in-files)).

### Stepping through a macro

After enabling the current project, select a macro and choose **Step Into**.
The editor highlights the statement about to run. This also works on the
read-only source of the selected Basic modules. Locked projects do not expose
source, breakpoints or locals.

| Key           | Action                                                    |
| ------------- | --------------------------------------------------------- |
| F8            | Start at the current procedure or step into the next call |
| Shift+F8      | Step over a call                                          |
| Ctrl+Shift+F8 | Run to the caller                                         |
| F5            | Run the current procedure or continue after a break       |
| Ctrl+Break    | Pause a running procedure started from the editor         |
| F9            | Add or remove a breakpoint on the current line while idle |
| Ctrl+Shift+F9 | Clear all breakpoints while idle                          |

You can also click a line number. Only executable statements can stop a run.
Choose **Edit Breakpoint Condition** on the toolbar, or open the **Breakpoints** tab, to
pause at a line only when an expression such as `i = 10` is True. It applies as you type it,
so F5 and F8 use it at once. A hollow marker shows
a breakpoint with a condition. Conditions can read what a [watch](#stepping-through-a-macro)
can and never call your procedures. If one cannot be checked, the macro pauses and the editor
says why. Conditions, like breakpoints, can be changed only while no macro runs.

Editing a module clears its breakpoints and their conditions. **Reset** and closing the editor
cancel the debugging run. Changes already made to the document remain.

Choose **Locals** to see scalar variables and their types. Select a caller in
**Call stack** to inspect its code and values. Execution always resumes from
the most recent call. Use **+** beside a variable to keep its name in
**Watches**, or type an expression there, such as `count > 10 And Len(name) = 0`.
Each pause shows its value and type in the selected frame, or why it has none.
The editor remembers up to 64 watches and 1,024 breakpoints for this project
session. Values are available only during a pause.

Watches never change the macro or the document. An expression works on copies of
the selected procedure's scalar variables, with their declared types, so it compares
and overflows as it would in the macro. It can also use the project's constants
(`Module1.Limit` too) and VBA's own functions. It cannot call the project's procedures: a watch on a procedure
with side effects would run it again at every pause, so the watch says the name
is not available instead. Module variables, objects, arrays, text over 256
characters, `Err` and `Rnd` are refused the same way. One pause may spend a second on
all watches together. Variables cannot be edited during a pause, and objects and arrays are not
listed or expanded: [the interpreter has no hook for either](#what-the-debugger-cannot-do). See [debugging a run](#debugging-a-run) for snapshot limits.

### Assigning and renaming macros

In an editable, unshared Excel workbook, Ctrl+click a form button, picture, shape,
connector or chart and use **View > Assign Macro**. Choose **(None)** to clear it.
Click an unselected object or use its keyboard button to invoke the assigned procedure.
Inside a group, each member can have its own assignment. If another shape
covers it, use the keyboard button to activate the intended member.
The procedure must belong to the current workbook, and the normal document consent
policy applies. A drawing with a click hyperlink, an external assignment or a legacy
control marker is excluded from independent drawing actions.

When you rename a standard module in Excel's VBA editor, local assignments such as
`[0]!Tools.Refresh` on form buttons, pictures, shapes and charts follow the new module
name. This also updates grouped objects and worksheet undo and redo entries. The procedure
must appear in the project's macro list. Unqualified names, external references and
expressions are left alone. Renaming does not run the macro or grant permission to run it.

The project saver also updates local `Module.Procedure` references in supported custom
ribbon callbacks, including public procedures with parameters. The two schemas use
[Office 2007 callback attributes](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-customui/5f3e35d6-70d6-47ee-9e11-f5499559f93a)
and [Office 2010 callback names](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-customui2/705d7883-e92a-467b-b5f6-b363f9d6918e).
Labels, control IDs and images are left in place. References in VBA source, dynamic XML
and project-qualified names still need manual review. PowerPoint stages the ribbon and
project together before encryption. Save As an Excel Binary Workbook also applies these
changes when the original unsigned project can be updated. Native callback checks are pending.

In Word, the same save updates the [macro names in the supplemental data](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-offmacro2/8b8c1c5f-ba88-4685-9410-6c30a315b632)
and [keyboard shortcuts](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/0ab7a8b6-842d-4bda-8c72-62ac9dd16b0d).
It also updates legacy form entry and exit references and literal `MACROBUTTON`
targets in the body, headers, footers, footnotes and endnotes. The macro name
can be quoted or split across instruction runs. The button label and saved field
result stay in place. These Word bindings accept both `Tools.Refresh` and
`Project.Tools.Refresh` when `Project` names this document's project. A conflicting
lookup key stops the save. Macros in attached templates, binary toolbar commands,
tracked and dynamically constructed field instructions still need manual review. The editor does
not run form events or install keyboard shortcuts.

Content-only package edits and merges also protect the shortcut table and
attached Word and Excel toolbar files. Their binary commands are kept as supplied.

The editor saves module changes with the document. When an edit introduces a VBA project in a
macro-free file, the save dialog offers the macro-enabled format. VBA can use MsgBox and InputBox.
Debug.Print writes to the Immediate window. In each standalone PowerPoint binding, View > Macros
opens the macro list. Save preserves the macro-enabled format. Save As PowerPoint Presentation
(.pptx) exports a macro-free copy.

### Office objects

| Product    | Supported objects and members                                                                                                                                                                |
| ---------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Excel      | `Application`, `ActiveWorkbook`, `ActiveSheet`, `Worksheets`, `Range("A1:B2")` and `Cells(row, column)`. Read or write `Value` and `Value2`.                                                 |
| Word       | `Application`, `ActiveDocument`, `Content`, `Range(Start, End)` and `Paragraphs`. Read the document name and a range's `Start`, `End` and `Text`. Assign `Range.Text` for inline text edits. |
| PowerPoint | `Application` and `ActivePresentation`. Read the presentation name, `Slides` (including `FindBySlideID`), `Shapes` (including `HasTitle` and `Title`) and `TextFrame.TextRange.Text`.        |
| Visio      | `Application`, `ActiveDocument` and `ActivePage`. Read the drawing name, pages, shapes and shape text.                                                                                       |

These objects apply to the open document. Collections support `Count`, `Item` and `For Each`.
Numeric collection indexes start at one.

- The Excel, Word, PowerPoint and Visio hosts declare their enum members as Long constants for
  the running project. You can use names such as `xlUp`, `wdParagraph`, `msoTrue` and `visTypeShape`
  in ordinary expressions, constant declarations and the Immediate window. The runner leaves
  the saved modules unchanged.
- Excel returns a two-dimensional array for a multi-cell range. Assign a two-dimensional array
  to copy values, or a scalar to fill the range. A range can address up to 4,096 cells. Writes
  are available in editable, non-collaborative workbooks and follow cell protection rules.
  A nested [Range.Range](https://learn.microsoft.com/en-us/office/vba/api/excel.range.range)
  resolves A1 strings relative to the parent range. Use
  [SpecialCells](https://learn.microsoft.com/en-us/office/vba/api/excel.range.specialcells)
  for blanks, constants, formulas, visible cells or the last used cell. Constant and
  formula filters can select numbers, text, logical values and errors. A one-cell
  request for blanks, constants or formulas searches the sheet within the usual cell limit.
  Blank searches include the empty rows and columns from A1 up to the last used cell.
  Formatting filters remain unsupported.

  `Range("B2:E5").SpecialCells(xlCellTypeVisible)` skips hidden and filtered rows and
  hidden columns. A one-cell visibility request returns that cell when everything is
  visible. With hidden rows or columns it returns the visible areas across the sheet.
  This matches desktop Excel 16.0.20625. The worksheet port's `visibility` callback
  supplies sparse row and column metadata. The host can return addresses and `CountLarge`
  for large selections without reading cell contents. Up to 100,000 row records and
  100,000 column overrides are inspected. Results can contain up to 256 areas.
  Reading values or writing still requires a bounded range.

  `Application` and `WorksheetFunction` support [Sum](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheetfunction.sum),
  `Count`, `CountA`, `Average`, `Min`, `Max`, `Product`, `Median`, `Mode`, `StDev`, `StDevP`, `Var`
  and `VarP`. Use `Match`, `VLookup` and `HLookup` for exact or approximate matches.
  `Index` on a range returns an editable range. On an array it returns a value
  or a one-based slice. `CountIf`, `CountIfs`, `SumIf` and `SumIfs` accept range
  criteria, including text wildcards. Calls accept up to 30 arguments and a total
  of 4,096 cells, array elements or repeated lookup comparisons.
  For example, if A1 contains `#N/A`, `Application.Sum(Range("A1"))` returns an Error value
  and `WorksheetFunction.Sum(Range("A1"))` raises error 1004.
  Ninety-five more worksheet functions (`Round`, `Large`, `Percentile_Inc`, `SumProduct`, `Text`,
  `Substitute`, `TextJoin`, `Npv`, `Pmt`, `NetworkDays`, `Norm_Dist` and others; an underscore
  stands for the dot of `PERCENTILE.INC`) run the workbook's own formula engine through the host's
  `evaluate` callback, so a macro and a cell formula give the same result. They live in the
  separate entry `ooxml-core/vba/run/excel` (about 11 KB gzipped; the budget's 144 KB counts the
  `ooxml-core/vba/run` it imports), which a host passes to `excelVbaHost` as `extras`
  (`ooxml-ui/xlsx` does); the Word, PowerPoint and Visio hosts never load it, and without it
  `excelVbaHost` offers the aggregates above only and the rest raise 438. `evaluate` reads only the
  open workbook: the host refuses it (error 1004) once that workbook is replaced or closed, so a
  `Range` of another workbook with the same sheet name cannot read the new workbook's cells. A `Range` argument is
  handed to the engine as a reference on its own sheet, so blank cells keep their meaning and the
  macro's earlier writes are seen; other values are passed as literals. Reads are bounded by the
  same 4,096 cells and text limits as the functions above. An array result comes back as a VBA
  array. The functions that take no reference (`Indirect`, `Offset`, `Subtotal`, `Aggregate`) and
  those Excel's `WorksheetFunction` does not have (`Mod`, `Sign`, `Sqrt`, `Exp`, `Len`) raise
  error 438, as does every function when the host gives no `evaluate`. An error value raises
  1004 from `WorksheetFunction` and is returned by `Application`.
  Each function takes as many arguments as Excel's own `WorksheetFunction` type information lists
  (29 for `AverageIfs`, `MaxIfs`, `MinIfs`, `Concat` and `TextJoin`, 30 for `Choose`, `Npv` and
  `SumProduct`, and so on). A VBA `Empty` argument acts as a blank cell (`Concat("a", Empty, "b")`
  is `"ab"`, `Trim(Empty)` is `""`, `IsNumber(Empty)` is False and `Text(Empty, "0.0")` is
  `"0.0"`); it needs the last cell of the sheet to be blank and raises 1004 otherwise.
  `MMult` returns a VBA array even of one element, and so does `Transpose` of a one-element array;
  `Transpose` of one cell or one value returns that value.
  The results are compared with `__fixtures__/excel-worksheet-functions.json`, recorded from
  desktop Excel by `src/core/scripts/vba-worksheet-functions-fixture.ps1`: Excel evaluates the same
  function as a formula over the same data sheet (not as a `WorksheetFunction` call from VBA), so
  a formula error value stands for a raised 1004, and a function that Excel's `WorksheetFunction`
  object lacks stands for 438. The fixture holds 392 cases for all 95 functions, with `Empty` in the first and last position of each and the five
  that Excel lacks. It does not cover an omitted trailing argument or a real VBA call into Excel.

- Excel macros can format cells through `Range.Font` (`Name`, `Size`, `Bold`, `Italic`,
  `Strikethrough`, `Underline` and `Color`), `Interior` and `WrapText`. For example,
  `Range("B2:C2").Interior.Color = RGB(240, 230, 90)` applies a solid fill. `Interior` reads and
  writes `Pattern` (the `xlPattern*` constants other than the gradients), `PatternColor`,
  `ColorIndex`, `PatternColorIndex`, `ThemeColor`, `PatternThemeColor`, `TintAndShade` and
  `PatternTintAndShade` (in `ooxml-core/vba/run/excel`; without it `Interior` has `Color` only). As in Excel, `Color` and `PatternColor` swap their stored fields when a
  fill changes between solid and a pattern, and a cell keeps its own pattern when a range is
  written. A palette index maps to the workbook's indexed color `n + 7`; reading `ColorIndex` of a
  color that is not on the palette returns the nearest one, which can differ from Excel's choice.
  Other `Interior` members raise error 438. For mixed values, font properties and wrapping
  return `Null`, and so do the new `Interior` members; the fill color returns zero.
  `ClearFormats` leaves cell content intact. It rejects a partial merge with error 1004.
  Formatting uses the same cell limits, edit permissions and undo history as other writes.
  Embedded hosts provide `cellStyle`, `applyStyle` and `clearFormats` on the worksheet port.
  Gradient fills are outside this support: reading `Pattern` returns the gradient constant, writing
  one raises error 1004, and writing a color over a gradient replaces it with a solid fill.
  `Range.Characters(Start, Length).Font` (also in `ooxml-core/vba/run/excel`) reads and writes
  `Name`, `Size`, `Bold`, `Italic`, `Strikethrough`, `Underline` and `Color` of those characters of
  a single text cell, and `.Text` returns them. It follows what Excel does when driven through COM:
  the span is clipped to the text, a length of 0 counts as one character, a start past the end
  changes nothing, a value that differs inside the span reads as `Null`, and a change that covers
  the whole text becomes the cell's own format. A number, a formula or an empty cell has no
  characters, so Excel (and this host) formats the whole cell. A negative start or length, or a
  range of several cells, raises 1004 (Excel accepts the latter). A cell carries at most 1,024
  runs (the limit of the collaboration codec, which drops the runs of a cell above it) and 32,767
  characters. A span never splits a surrogate pair: it widens to the whole pair, because the shared
  text of a collaboration session turns a lone half into U+FFFD and the runs no longer fit it. The write is one undo step; the runs save and reload with the
  other runs of the cell kept. `Range.Font` reads the fonts of the runs of
  a rich-text cell, `Null` where they differ, and a change to it reaches every run, which keeps its
  other properties.
- Word range positions are zero-based and cover the main body. Paragraph text includes its
  ending mark. Ranges track edits made through the host. Use `Selection.TypeText` and
  `Selection.TypeParagraph` to type at the insertion point. `Options.ReplaceSelection` applies
  to the current host session. A range or selection can access `Paragraphs` and `Characters`,
  select its `WholeStory`, or use `Move`, `MoveStart` and `MoveEnd` with `wdCharacter` or
  `wdParagraph`. Plain text edits require an editable, non-collaborative document with
  Track Changes off. The editor applies
  its normal protection and undo rules. [Word Range object](https://learn.microsoft.com/en-us/office/vba/api/word.range)
  Use [Find.Execute](https://learn.microsoft.com/en-us/office/vba/api/word.find.execute)
  on a range or selection for literal searches, whole words, case-sensitive matches,
  backward searches and replacement. The host accepts `^p`, `^t` and `^^`. Each search
  handles up to one million characters and replace-all accepts up to 256 matches.
  Wildcards, formatting searches and interactive wrap prompts remain unsupported.
- Use `Range.Font` or `Selection.Font` to read or set `Bold`, `Italic`, `Name` and
  `Size`. Word reports `wdUndefined` for mixed switches and sizes and an empty
  name for mixed families. `wdToggle` inverts the first character's setting and
  applies it to the whole range. Sizes from 1 to 1638 points round down to the
  next half point. Set `Selection.Font` at the active insertion point to format
  the next `Selection.TypeText`. Word accepts valid font changes on an independent
  zero-length `Range` without changing the text or the next insertion.
  The editor preserves the selection and supports Undo for range formatting.
- Use `Range.ParagraphFormat`, `Selection.ParagraphFormat` or `Paragraph.Format`
  for `Alignment`, `SpaceBefore` and `SpaceAfter`. Choose left, center, right
  or justified alignment. Word rounds spacing from 0 to 1584 points to the
  nearest twentieth of a point. Mixed settings return `wdUndefined`.
  A Word range ending at the next paragraph's start excludes that paragraph.
  In a plain Word table, format text and paragraphs across a row, an entire
  table or part of a cell range. Formatting a cell end marker by itself,
  automatic spacing and spacing before or after counted in lines remain unsupported.
- `ParagraphFormat` and `Paragraph` also read and set `LineSpacingRule`, `LineSpacing`,
  `LeftIndent`, `RightIndent`, `FirstLineIndent` (negative for a hanging indent), `KeepWithNext`,
  `KeepTogether`, `PageBreakBefore` and `WidowControl`. `LineSpacing` is in points, 12 for a line.
  Setting it under `wdLineSpaceSingle`, `wdLineSpace1pt5` or `wdLineSpaceDouble` gives that many
  lines, and changing only the rule keeps the distance; Microsoft's pages leave both open and they
  were not compared with Word. An indent that a list decides cannot be read, though it can be set.
  Indents counted in characters and those of right-to-left paragraphs can be neither. Each case
  raises error 4605.
- `InchesToPoints`, `CentimetersToPoints`, `MillimetersToPoints` and `LinesToPoints` work with and
  without `Application`.
- Use `ActiveDocument.FormFields("Name").Result` for a legacy text or drop-down form field of the
  body, and `.CheckBox.Value` for a check box. They can be set in a form protected for filling in.
- Use `ActiveDocument.Tables(1).Cell(1, 2).Range.Text` for a Word table cell.
  Row and column indexes start at one. A cell's text ends in a carriage return
  and character 7. Together these count as one position in the main story.
  Assigning text to the cell preserves this marker. `Selection.TypeText` can
  replace the selected cell's contents through the editor's undoable transaction.
  Word accepts paragraph cells in rectangular tables and existing horizontal
  or vertical merges. After a horizontal merge, `Cell(row, column)` counts
  physical cells in that row. A vertical continuation contributes a marker
  to the text positions and is skipped by `Range.Cells`. Check `Table.Uniform`
  first. Accessing an individual row with vertical merges raises 5991.
  Accessing a column with varying row widths raises 5992. Column counts in
  partial ranges and cell counts across table boundaries can differ from Word.
- [Cell.Merge](https://learn.microsoft.com/en-us/office/vba/api/word.cell.merge)
  and [Cell.Split](https://learn.microsoft.com/en-us/office/vba/api/word.cell.split)
  use the editor's table commands and support Undo. For example,
  `t.Cell(1, 1).Merge MergeTo:=t.Cell(1, 2)` combines the first two cells.
  `t.Cell(1, 1).Split NumColumns:=2` splits the merged cell. Refresh references to
  other cells or ranges inside the changed table before using them again.
  These operations require plain, editable tables. Nested tables, fields,
  controls, hidden content and ambiguous rectangles are refused. A split
  accepts at most 63 rows or columns and 1,024 cells. The projected table
  grid must fit within 4,096 positions. Integrations supply `editTable` on
  the Word story port.
- Excel worksheet and chart document modules bind by a unique code name. For an Excel add-in,
  `ThisWorkbook` refers to the add-in. The host does not expose a caller workbook, so it
  refuses implicit range writes that would otherwise edit the add-in by mistake.
- A host can run a macro of one workbook for another: `excelVbaHost` takes the workbook that owns
  the project as `linked`, with sheet ports that only read. As in Excel, `ThisWorkbook` and the document modules are then the linked
  workbook, while `ActiveWorkbook`, `ActiveSheet`, `Selection` and unqualified ranges stay the open
  one. Unlike Excel, the linked workbook is read-only: changing, selecting or activating anything in
  it raises 1004. It is not recalculated, the functions that use the formula engine take ranges of
  the open workbook only, and changes in the open workbook raise no events in it. The spreadsheet
  editor uses this for a button whose macro is in another workbook, after asking the user (see
  [Macros in a linked workbook](embedding.md#macros-in-a-linked-workbook)). Give both hosts the same
  `application` object to share `Application.EnableEvents`, and `VbaRunner` a `settle` callback to
  let the open workbook's event handlers end before the linked macro goes on. An `allowed` callback is
  asked before each request of a run; false stops the Worker before the request does anything.
- In editable sessions, PowerPoint can replace supported shape text, and Visio can replace
  plain shape text and set supported ShapeSheet cell results. These writes go through the
  editor's edit and undo commands. A stale object or a document change can stop a write.
  PowerPoint `TextRange.Find` and `TextRange.Replace` return the first matching or
  replaced range, or `Nothing`. `After` counts characters within the supplied range.
  A returned range's `Start` is one-based within the shape. Literal searches support
  `MatchCase` and `WholeWords`.
  On supported text shapes, `TextRange.Font` edits `Name`, `Size`, `Bold`,
  `Italic` and `Underline` on a nonempty range. Mixed bold and italic return
  `msoTriStateMixed`, a mixed family returns an empty string, and size and
  underline reflect the first character. Font changes support undo and redo.
  In integrations, supply a `font` port on the shape to read and apply these edits.

### Recorded macros in Excel

The members Excel's macro recorder writes most live in `ooxml-core/vba/run/excel-edits`, which a host
passes to `excelVbaHost` as `extras.edits` (`ooxml-ui/xlsx` does). A host that passes nothing keeps
every other member, `SpecialCells` and `Find` included. The worksheet port's `edit()` hands the new
ones the workbook's own `EditSession`, and every member runs the same command as the editor's ribbon.
Each call is one undo step, follows sheet protection, and is refused with error 1004 in a read-only,
shared or linked workbook.

| Object                 | Members                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |
| ---------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `Range`                | `Copy`, `Cut`, `PasteSpecial`, `Insert`, `Delete`, `Clear`, `ClearComments`, `ClearNotes`, `ClearHyperlinks`, `Borders`, `BorderAround`, `HorizontalAlignment`, `VerticalAlignment`, `Orientation`, `IndentLevel`, `AddIndent`, `ShrinkToFit`, `ReadingOrder`, `Locked`, `FormulaHidden`, `Style` (write only), `ColumnWidth`, `RowHeight`, `Hidden`, `AutoFit`, `Sort`, `AutoFilter`, `FillDown`, `FillUp`, `FillLeft`, `FillRight`, `AutoFill`, `Replace`; `NumberFormat`, `WrapText`, `ClearContents`, `ClearFormats` and `MergeCells = False` on whole rows and columns |
| `Font`                 | `ThemeColor`, `TintAndShade`, `ColorIndex`, `FontStyle`, `ThemeFont`, `Superscript`, `Subscript`; `OutlineFont` and `Shadow` only as False                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| `Sheets`, `Worksheets` | `Add`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       |
| `Worksheet`            | `Copy`, `Move`, `Delete`, `Paste`, `Tab`, `Sort`, `AutoFilter`, `AutoFilterMode`, `FilterMode`, `ShowAllData`                                                                                                                                                                                                                                                                                                                                                                                                                                                               |
| `Sort`, `SortFields`   | `SetRange`, `Header`, `MatchCase`, `Orientation`, `SortMethod`, `Apply`; `Add`, `Add2`, `Clear`, `Count`, `Item`                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| `Application`          | `CutCopyMode`, `DisplayAlerts`, `ScreenUpdating`                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |

- **Limits.** One call formats, copies, sorts or fills up to 100,000 cells and sizes or hides up to
  20,000 rows; more raises error 1004. All areas of a range count together, and so do the formats that
  inserted rows and columns take from the ones before them. A whole row or column counts only the used
  part of the sheet, and takes a format as a whole instead of cell by cell. Reading alignment, fonts or
  borders of a range keeps the limit of 4,096 cells.
- **Protected sheets.** A member does what the sheet's protection allows, within the limits Excel sets
  for macros: `AutoFilter` and `ShowAllData` are refused even where filtering is allowed, and
  `ClearFormats` on locked cells even where formatting is. A style or a paste never unlocks a cell. A
  copy of a cell with a hidden formula holds its result, not the formula.
- **Copy and paste.** `Copy` and `Cut` without a destination remember the cells until the macro ends,
  cells are inserted or deleted, or `CutCopyMode` is set (to True as well, as in Excel). The system clipboard is neither
  read nor written, so a macro cannot paste what you copied before it started. Unlike Excel, a paste
  takes the cells as they are when it happens.
- **Alerts.** `DisplayAlerts` and `ScreenUpdating` can be read and set, and last for the run. No
  member asks a question here: deleting a sheet can be undone. Setting `DisplayAlerts` to False
  answers none of the editor's own questions.
- **Refused forms.** A form of a member that the editor does not carry out raises error 445 with its
  name, such as "Range.AutoFill with Type 10 is not supported.": copying to a new workbook or between two
  workbooks, inserting cut cells, transposing whole rows or columns, sorting by color, icon or
  `OrderCustom`, filtering by icon or groups of dates, `AutoFill` types from `xlFillValues` on,
  `AddIndent = True`,
  `Replace` with formats, and `Sheets.Add` of anything but a worksheet. Wrong arguments raise 1004,
  as in Excel.
- **Differences.** `Replace` does not remember its options for the next call and raises one `Change` for
  all the cells it changed, where Excel raises one for each. `FillDown` and `FillRight` on whole columns
  and rows stop at the end of the used area. `Range("A1:B2,B2:C3")`
  joins overlapping areas. Cutting a whole column does not move its width. Adding or deleting a sheet
  lets the macro go on, but the public variables of the project start over once it has ended.

Border weights and line styles, widths, defaults and errors follow desktop Excel 16.0.20625, read
through its documented object model.

### Worksheet events in Excel

Bind document modules to the corresponding `documentObjects` from the Excel host.
After a successful VBA value or formula write or `ClearContents`, the runner calls
`Worksheet_Change(Target)` and then `Workbook_SheetChange(Sh, Target)` when present.
A multi-area edit supplies a single range; `Cut` raises one for the cells it left and then one for
the cells it filled. Formatting and rejected edits produce no
change notification. Insert, Delete, a paste, a fill and `Replace` raise one, and a sort or a filter
none, as in Excel. Set `Application.EnableEvents = False` before writing from a handler
that would otherwise call itself, then restore the previous setting on every exit path.
After you enable macros, the spreadsheet editor also sends events for committed cell
edits, range selection and sheet switches in an editable, unshared workbook.
Ctrl+Enter and multi-area clears send one change per affected sheet, with up to
256 areas after adjacent cells are combined. Rolled-back commands and batches
that shift row, column or sheet addresses are excluded.
Opening, replacing or disabling the workbook never grants consent. The editor queues
up to 64 actions while handlers run. Remote changes, recalculation, formatting and
undo or redo do not generate cell change events.

`Worksheet_Calculate` and `Workbook_SheetCalculate(Sh)` run for each sheet with formulas that an edit
computed: before `Change` when a value was entered or cells were deleted, and after it when cells were
inserted, pasted, cut or replaced. What was computed while `EnableEvents` was off raises nothing later.
A copied sheet raises none, unlike in Excel. Rows that you hide or filter raise `Calculate` as in Excel;
turning a filter on without choosing from it, and rows that a macro hides or filters, do not yet.
Formatting and sizes raise neither. `Workbook_NewSheet(Sh)` runs for a sheet that you or a macro insert, not
for a copy.

A double-click or right-click on cells runs `Worksheet_BeforeDoubleClick(Target, Cancel)` or
`Worksheet_BeforeRightClick(Target, Cancel)` and then the workbook's `SheetBeforeDoubleClick` or
`SheetBeforeRightClick`. `Cancel = True` in either keeps the editor from editing the cell or opening
its menu, and so does a handler that fails. The editor waits only when the project has such a handler.
Double-clicks count in the normal and the page layout view. Clicks made by a script on the page never
run a handler, and neither does the keyboard's menu key.

Changing the selection through a macro raises
[`Worksheet_SelectionChange(Target)`](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheet.selectionchange)
and [`Workbook_SheetSelectionChange(Sh, Target)`](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.sheetselectionchange).
Switching sheets deactivates the previous worksheet and activates the new one.
For each sheet the worksheet handler runs before its workbook counterpart.
Provide the current selection through the host's `selection` callback to suppress
duplicate notifications and report the actual selection after `Range.Activate`.
For edits outside a running macro, call `bindings.worksheetEvents(action)` with
the worksheet's stable identity. Pass each returned module, event and argument
list to `runner.fireEvent` in order and stop at the first failed result.

For an editable, unshared workbook with macros enabled, the editor's **Save** and
**Save As** commands run [`Workbook_BeforeSave(SaveAsUI, Cancel)`](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.beforesave)
before writing the Excel package. `SaveAsUI` is true for **Save As**. Set `Cancel = True`
to stop the save. Changes made before the write go into the file. The
[`Workbook_AfterSave(Success)`](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.aftersave)
handler sees the new file name after a successful Save As, or `False` on a failed write.
Changes it makes remain unsaved. For a browser download, success means the editor
handed the bytes to the browser. The browser decides where the download finishes.

**File > Close** runs [`Workbook_BeforeClose(Cancel)`](https://learn.microsoft.com/en-us/office/vba/api/excel.workbook.beforeclose)
before asking about unsaved changes. A true `Cancel` keeps the workbook open.
All three handlers respect [`Application.EnableEvents`](https://learn.microsoft.com/en-us/office/vba/api/excel.application.enableevents).
Recovery, export, conversion copies and direct `saveBytes` or `download` calls do not raise
save events. Closing a browser tab or replacing a document through the embedding API
does not run a close handler.

In every editor, whatever writes the document waits for a macro that runs, so no file holds half of
what a macro does: **File > Save** and **Save As**, a copy in the document's own format, AutoSave and
recovery copies, the version that live changes store, and what a host asks for (`save()`,
`saveBytes()`, `getContent()`, `getSaveSnapshot()`, `saveDrawing()`). In a workbook that includes a
macro of a linked one. The wait also lasts while the macro waits for an answer to its message box.
Replacing the document ends the macro, and a save that waited fails and stores nothing. In the
spreadsheet editor **File > Close** waits too; the other editors ask about unsaved changes, and closing
ends the macro. PDF files, pictures and prints are made from the document as it is.
One macro runs at a time: another one does not start meanwhile, while event handlers still run within
the macro that caused them.

An embedding host can pass an action to `bindings.workbookEvents`. Call
`runner.fireEvent(module, event, args)` for the returned handler and check the last
returned argument for cancellation on `BeforeSave` or `BeforeClose`.

The worker accepts up to 16 notifications per host reply, 256 pending and 4,096 per run.
The worker runs the worksheet handler and then the workbook handler before the
next VBA statement. They share the calling macro's execution limits.

### Control events in document modules

A host can declare the names of the controls on a sheet, page or slide in
`documentObjects[].controls`. The module's `Name_Click`, `Name_Change`,
`Name_GotFocus`, `Name_LostFocus`, `Name_SpinUp`, `Name_SpinDown`, `Name_Scroll` and
`Name_DropButtonClick` handlers can then run. Call `runner.fireControl(module, name, event)`
when the user acts on a control, and `objects.notifyControl(object, name, event)` when
a macro changes one. Events that take arguments, such as `DblClick`, are not supported.

Up to 256 controls of a module can have events. A repeated name, or one that the
document's class already uses, gets none. The Worker checks each event against the declared names.

The editors do not declare controls yet: ActiveX controls in a file are shown as
pictures and their handlers do not run.

### UserForms

`project.userForm(name)` returns a read-only layout snapshot from the Office
designer. It includes the caption, modal setting, control names, initial values
and bounds in points for top-level labels, text boxes, check boxes and command
buttons. Applications can also inspect option groups, toggle buttons,
single-column list and combo boxes, spin buttons and scroll bars. The
snapshot includes selection and input settings, numeric bounds, step sizes
and orientation where applicable. An unknown, protected, incomplete or unsupported design returns
`undefined`. The reader never instantiates native controls. The original
designer streams are preserved when code changes.

After consent, use `bindVbaUserForm(objects, module, options)` for a form module
or `bindVbaUserForms` for several forms. Supply the list of named controls and render `onChange`
snapshots as plain text. The kinds are those the reader knows (see [form controls](#form-controls)).
Load the returned `module` and `documentObject` with the rest of the project, then call
`await form.initialize(runner, loaded)` and check the result before running the macro.

Use `Show vbModeless`, or specify `showModal: false` for a modeless design. The
host delivers Initialize, Activate and Deactivate. Call `form.act(name, action)` for what the
user does to a visible, enabled control: `{ kind: 'text', value }`, `{ kind: 'press' }`,
`{ kind: 'select', rows, active }`, `{ kind: 'spin', up }` or `{ kind: 'scroll', value, done }`.
The optional `active` is the row a multi-select list moved to, which `ListIndex` reports. It
changes the control and runs the handlers of the events that raises. `form.input(name, text)` and
`form.click(name)` are short for the first two.
A macro that assigns a different value also triggers the control's
[`Change` handler](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/change-event)
before the next statement, including during `UserForm_Initialize`. A check box
also raises [`Click`](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/click-event).
Assigning the same value again leaves both handlers idle.
Dispose the binding on reset, replacement or close. The host supplies the design and UI.
The built-in editors display supported forms only after macro consent and a
call to `Show`. They initialize each form on first use. The dialog identifies
itself as a VBA form and displays document captions as plain text. Closing
the window or pressing Escape hides the form and preserves its fields.
Use `Unload Me` or `Unload FormName` to run `QueryClose` with `vbFormCode`
and discard the fields if the handler allows it. Replacing the document,
editing the project or resetting the session discards the form. So does `End`, and an
Initialize handler that fails, also when the caller's `On Error Resume Next` hides the failure:
the next use starts from the design again, with empty lists.

Code can call `UserForm_Initialize` as an ordinary procedure, a common way to clear a form: from the
form's module by its name or through `Me`, and from another module through the form's name, or in a
`With` block of that name, when the handler is not `Private`. On a form that is not loaded the handler runs twice, first as the event.
`vba-interpreter` takes such a call for the form's first use and skips it, so the Worker compiles a
copy of the form's module in which the handler has another name and a short procedure stands in as
the event. Errors, positions and the debugger show the module as it is written.

Known gap: a call through a variable that holds the form, through `CallByName` or from the Immediate
window still does not run the handler.

The dialog is the element `office-ui-vba-user-form`, in a chunk of its own that a session loads for
a project with a form it can run. If the chunk cannot be loaded, macros run with their forms
unavailable and the editor shows a notice. To use the element yourself, await `loadVbaUserForm()`
from `ooxml-ui/vba`. `registerVbaElements()` defines the other elements at once and starts that load
(and the one of the Basic module picker, `office-ui-vba-basic-picker`) without waiting for it.

Hosts can use `form.initialize(runner, loaded, { defer: true })` to defer
initialization on a Worker advertising `loaded.lazyUserForms`. Earlier Workers
initialize immediately. A host can call `form.hide()` to dismiss the window.
Only the default instance of a form is bound. The built-in editors run forms with every control
the reader supports, except check boxes or toggle buttons whose
`TripleState` is set. Those forms remain available for inspection and preservation. So does a form
with frames or other containers: the reader reports no design for it. The editor cannot change the
design or reproduce custom styling or third-party controls.

The Immediate window runs most statements in a copy of the program. The copy never initializes a
form the program already loaded, and `Load` and `Unload` of such a form are refused there. What a
copy leaves in a hidden form it loaded itself is discarded. Show a modeless form from a macro
rather than from the Immediate window, where its first event would initialize it again.

#### Form controls

| Control                  | Members beside those every control has                                                                                                    | Events                         |
| ------------------------ | ----------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------ |
| Label                    | `Caption`                                                                                                                                 |                                |
| Command button           | `Caption`, `Value` (True presses it)                                                                                                      | `Click`                        |
| Text box                 | `Text`, `Value`, `MaxLength`, `MultiLine`, `WordWrap`, `EnterKeyBehavior`, `TabKeyBehavior`                                               | `Change`                       |
| Check box, toggle button | `Caption`, `Value` (True, False or Null)                                                                                                  | `Change`, `Click`              |
| Option button            | `Caption`, `Value`, `GroupName`                                                                                                           | `Change`, `Click`              |
| List box                 | `AddItem`, `RemoveItem`, `Clear`, `List`, `ListCount`, `ListIndex`, `Selected`, `MatchEntry`, `MultiSelect`, `Text`, `Value`              | `Change`, `Click`              |
| Combo box                | `AddItem`, `RemoveItem`, `Clear`, `List`, `ListCount`, `ListIndex`, `Style`, `MatchEntry`, `MatchRequired`, `MatchFound`, `Text`, `Value` | `Change`, `Click`              |
| Spin button              | `Value`, `Min`, `Max`, `SmallChange`, `Orientation`                                                                                       | `Change`, `SpinUp`, `SpinDown` |
| Scroll bar               | `Value`, `Min`, `Max`, `SmallChange`, `LargeChange`, `Orientation`                                                                        | `Change`, `Scroll`             |

Every control has `Name`, `Enabled`, `Visible`, `Tag` and `ControlTipText`, and all but the label
have `TabStop` and `SetFocus`. `Name`, `ListCount` and `MatchFound` are read-only; the other
properties can be assigned. Assigned values convert as VBA converts them, so
`Total.Caption = Amount.Value` shows a number.

The events follow Microsoft's pages for [Click](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/click-event),
[Change](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/change-event)
and [Scroll](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/scroll-event):

- Selecting an option clears the others with its group name. Each raises `Change`; only the one
  that became True raises `Click`.
- A list or combo box raises `Click` once a row is certain. Typed text that two rows share raises
  only `Change`. Setting a value to Null never raises `Click`.
- `Scroll` runs while the user drags the scroll box, with the current `Value`, and `Change` when
  the box is released. The keyboard, a click beside the box and code raise `Change` alone. `Min` may
  be larger than `Max`.
- `SpinUp` and `SpinDown` run for each press, also at the limit, where `Value` and `Change` rest.
- With [`MultiSelect`](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/multiselect-property-microsoft-forms)
  `fmMultiSelectMulti` a click or Space turns one row on or off and the arrow keys only move. With
  `fmMultiSelectExtended` Shift and Ctrl extend the selection.
  Typing in a list, or in a combo box whose user may only choose, moves to a row by the
  [`MatchEntry`](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/matchentry-property)
  of the design or a macro: to the next row that starts with the letter, to the first that starts
  with all that was typed within a second, or not at all. That row
  becomes the selection, except in a `fmMultiSelectMulti` list, where typing selects nothing. A
  design that leaves `MatchEntry` out means `fmMatchEntryNone` but is read as
  `fmMatchEntryFirstLetter`. Combo boxes with a text field suggest rows as the browser does, whatever
  their `MatchEntry` says.

- In a text box with `MultiLine`, [`EnterKeyBehavior`](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/enterkeybehavior-property)
  gives Enter to the text and [`TabKeyBehavior`](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/tabkeybehavior-property)
  gives Tab to it; Ctrl+Enter always starts a line and Shift+Tab always leaves the box. Browsers
  keep Ctrl+Tab for themselves. What a user types reaches the macro with `vbCrLf` between the
  lines, and each counts as two characters of `MaxLength`; what does not fit is cut. Text a macro
  sets keeps its own line breaks until the user edits it.

These parts were not compared with desktop Office: how `MaxLength` counts a line break, that the
Default button comes before the next control when Enter leaves a multi-line text box, the order of events where the pages give none
(an option losing its value comes first, `Change` comes before `SpinUp`), what stays selected when
a selected row is removed (nothing), that a list keeps each item as text, and that
`List` of an empty list is Null. Nor were changes a macro makes to the settings of a control:
`MultiSelect` between one row and several clears the selection without an event, a selected option
that moves to a group with a selected one turns off, `MaxLength` leaves longer text as it is, and a
value the setting does not have raises error 380. A list has one
column. A multi-select list raises `Change` but not `Click`.

The lists of one form hold up to 10,000 rows and 1,048,576 characters together. More raises
"Out of memory" (error 7). An event handler that sets off itself or another handler without end
stops at the run's event and call depth limits.

A form can be used from the keyboard alone. Tab follows the design's tab order and skips a control
whose `TabStop` is False. An option group is one stop, and the arrow keys choose within it. Enter
presses the form's Default button unless a command button or drop-down list has the focus, moves on
from a text box when the form has no such button, and Escape presses its Cancel button, or hides a form without one. Screen readers announce a field by
the label that comes before it in the tab order, then by its `ControlTipText` or its name.
`MatchRequired` marks unmatched text as invalid but does not hold the focus in the box.

For modal interaction the host must set `allowModal: true` when binding the form
and use a worker with `loaded.modal === true`. Without either condition, modal
`Show` raises error 445. Connect the UI controls to `form.act`
before awaiting the run. With `Show vbModal` the caller waits
while the user edits the form. A control handler can call `Me.Hide` to let the
caller continue. Only one modal form can be open at a time. Its events share the
caller's statement limits and wall deadline. Cancelling the run dismisses the form.

### LibreOffice Calc, Writer and Impress modules

Open an ODS spreadsheet, ODT document or supported ODP presentation with a local Basic library.
Press **Alt+F8** for the macro list or **Alt+F11** to review the source. Choose each module
you need, including any modules it calls, then select **Continue**. The first selection
starts empty. You can inspect the selected code before enabling it.

Only enable modules you trust. Enabling them does not run an opening macro. Choose a
procedure and select **Run** to start it in the sandbox. Changing the selection or opening
another document clears consent and stops the previous worker. The source is read-only.
Keep the original OpenDocument file. Ordinary spreadsheet copies and DOCX or PPTX exports
omit the Basic libraries.

In the Word demo, choose **Browse files** to open a DOCM or ODT file directly.
Use **View > Macros** to choose and run a procedure. Saving a DOCM after
editing body text preserves its unchanged VBA project. When you reopen
the file the editor asks for consent again. Saving an ODT creates a DOCX copy.

The presentation importer supports ODP slides made of simple text frames with explicit
dimensions. It preserves their order, names, positions, plain text and slide visibility.
Empty title, subtitle and outline placeholders keep their position in the list of
shapes. The PowerPoint copy represents them as empty text boxes.
It rejects unsupported drawings or ambiguous names and stacking order so a macro cannot
silently target the wrong shape. The PowerPoint copy uses a new layout and omits notes,
effects and styling. Review the slide text and positions before sharing it.

Applications can also select plaintext Basic modules from ODS, ODT or ODP files and run
supported source through the same worker. Ordinary `loadOds` imports spreadsheet data and
reports the presence of a Basic catalog in `hasBasicCatalog`. It leaves library validation and
module selection to the caller. Ask for consent for the selected source in the open document
before running a procedure.

```ts
import { readOdsBasicModule } from 'ooxml-core/xlsx/ods';
import { calcVbaHost, calcVbaModule, VbaHostObjects, VbaRunner } from 'ooxml-core/vba/run';
import { createVbaSandboxChannel } from 'ooxml-ui/vba/host';

// workbookPort is the same editor-backed input accepted by excelVbaHost.
const source = await readOdsBasicModule(bytes, 'Totals', 'Standard');
const module = calcVbaModule('Totals', source);
const objects = new VbaHostObjects();
const bindings = calcVbaHost(workbookPort)(objects);
const runner = new VbaRunner({ start: () => createVbaSandboxChannel(), objects });
try {
	const loaded = await runner.load({ ...bindings, modules: [module] });
	if (!loaded.diagnostics.length && (await confirmRun(module))) {
		await runner.run('Totals.Report');
	}
} finally {
	runner.dispose();
}
```

For any of the three formats, import `readOpenDocumentBasicModule` from `ooxml-core/vba`.
Pass the bytes, document kind (`spreadsheet`, `text` or `presentation`), module name and
optional library name. Use `basicVbaModule(name, source)` from `ooxml-core/vba/run`
to adapt the selected source. The reader checks the package type and reads one module.
The application supplies the document content and edit callbacks separately.

For an import dialog, call `listOpenDocumentBasicModules(bytes, kind)` from
`ooxml-core/vba/run` to list local library and module names without reading the
module bodies. Pass the selected pairs to `inspectBasicVbaProject(bytes, kind, selection)`.
The snapshot exposes read-only source through `modules()`, procedure lists
through `procedures(name)` and explicitly runnable entries through `macros()`.
Only the selected modules are parsed. The reader detects the dialect from each
module's options. It neither loads the Worker nor follows document events.
After consent, pass `project.runnableModules()` and `project.projectName` to the runner.

To call procedures across modules, import `readBasicVbaProject` from `ooxml-core/vba/run`.
Select every dependency explicitly. For example, `Entry.Report` may call
`Helpers.Total` or `Reports.Helpers.Total` when both modules are loaded together.
The runner also accepts `runner.run('Standard.Entry.Report')`. Library names
ignore case. Only the selected library and module pairs are available.
Keep each library prefix and module name on one line. Inside modules with
conditional compilation, use `Module.Procedure`.

```ts
const project = await readBasicVbaProject(bytes, 'spreadsheet', [
	{ name: 'Entry' },
	{ library: 'Reports', name: 'Helpers' },
]);
const loaded = await runner.load({ ...bindings, ...project });
```

The project reader accepts local, unprotected libraries in unsigned packages. It checks
the manifest and library lists. Selected modules share one namespace, so names must
be unique across libraries. Request consent for the selected modules before running
any code. The host also exposes UNO service queries and lists sheet and slide names.

For plain Basic, select a module with `{ name: 'Main', dialect: 'basic' }` or pass
its source to `plainBasicModule`. This accepts the shared syntax with or without
`Option VBASupport 0`. The interpreter treats `doc = ThisComponent` as an object
assignment when `doc` is an Object, a Variant or an implicit variable. A Variant
can hold a scalar on the next assignment. The runner preserves the original
source and selects this behavior independently for each module. Library-qualified
references require modules without conditional compilation.

In a project containing a selected plain Basic module, `As New`, `New` and
`CreateUnoStruct` can create local records of these `com.sun.star` types.

- `beans.PropertyValue` and `beans.NamedValue` accept scalar values.
- `table.CellAddress` and `table.CellRangeAddress` hold coordinates.
- `awt.Point`, `awt.Size` and `awt.Rectangle` hold geometry.
- `util.Date`, `util.Time` and `util.DateTime` hold calendar and time fields.

Each run can create up to 1,024 records, with at most 16,384 text characters per
field and 1,048,576 characters across assignments. The records stay in the Worker.
They cannot start external services or pass through a document host call.

By default the module must declare [Option VBASupport 1](https://help.libreoffice.org/latest/en-US/text/sbasic/shared/03103350.html).
Use VBA syntax, including `Set` for object assignments. For example, this module writes a total
to B1 on the first worksheet.

```vb
Option VBASupport 1
Option Explicit
Sub Report()
    Dim s As Object
    Set s = ThisComponent.Sheets.getByIndex(0)
    s.getCellByPosition(1, 0).Value = WorksheetFunction.Sum(Worksheets(1).Range("A1:A10"))
End Sub
```

Calc sheet cursors support `gotoStartOfUsedArea` and `gotoEndOfUsedArea`. Read
`CellAddress` or `RangeAddress` for zero-based coordinates. The controller can
activate a sheet, select a range and return the current selection when the editor
supplies those operations.

The Calc host supports `ThisComponent.CurrentController.ActiveSheet`, sheet lookup by name
or zero-based index, [cell and range access](https://api.libreoffice.org/docs/idl/ref/interfacecom_1_1sun_1_1star_1_1table_1_1XCellRange.html)
by name or position (column first, then row), single-cell `Value` and `String`, and
[DataArray](https://api.libreoffice.org/docs/idl/ref/interfacecom_1_1sun_1_1star_1_1sheet_1_1XCellRangeData.html)
as an array of rows. A write must match the entire rectangle. The workbook port handles edits,
protection and undo. This API does not run document events, load external services or provide a
general Basic or UNO runtime.

Cells, ranges and sheet cursors support `CellBackColor`, `IsCellBackgroundTransparent`,
`CharColor`, `CharWeight`, `CharPosture`, `CharHeight`, `CharFontName` and
`IsTextWrapped`. Read or write a property directly or use `getPropertyValue` and
`setPropertyValue` with one of those names. The limit is 4,096 cells per operation.
Use RGB hex values such as `&H112233` or `-1` for automatic text color or no fill.
Plain Basic uses [LibreOffice's RGB order](https://help.libreoffice.org/latest/en-US/text/sbasic/shared/03010305.html).
`RGB(17, 34, 51)` produces `&H112233`. Read the channels with `Red`, `Green`
and `Blue`. Under `Option VBASupport 1`, the same `RGB` call produces
`&H332211`, which follows VBA byte order. UNO color properties still expect `&H112233`.
ODS keeps automatic text color distinct from explicit black. Mixed values read as
Calc defaults. The editor supports normal and bold weight, upright and italic text,
font names of up to 31 characters and heights from 1 to 409.55 points in twips.

### Saving selected Calc modules

In the spreadsheet editor, open an ODS workbook with local Basic modules.
Choose **File > Save As**, keep the ODS format and select **Save**.
No modules are checked initially, even if you enabled some to run.
Select each module you want to keep, including any helpers it calls, and
choose **Save with selected macros**. To omit all scripts, leave every box
unchecked and choose **Save without macros**. Both choices save a separate
copy and keep the original open with its unsaved edits. Cancelling writes
nothing. The picker does not run code or change which modules can run.
Ordinary Save, programmatic downloads and flat FODS exports omit scripts.

`saveOds` omits scripts by default. To retain specific existing modules, supply the
original package and select them by library and name. Save the result as a copy.

```ts
const output = await saveOds(book, {
	basicModules: { source: originalBytes, modules: [{ name: 'Totals', library: 'Standard' }] },
	onLoss: (messages) => showWarnings(messages),
});
```

Only plaintext standard modules in listed local writable libraries can be copied.
The writer rebuilds the catalog and module lists. It omits dialogs, event bindings,
links, other scripts and unselected modules. Signed, encrypted, protected or flat
sources are unsupported. Reopening the output requires a fresh trust decision.

### Writer and Impress

Use `writerVbaHost` with the Word main story callbacks for `ThisComponent.Text`,
text cursors, selection, insertions and control characters. String reads use LF by
default. Set `lineEnding: '\r\n'` for Windows behavior. A text cursor can move
between paragraphs. `Text.createEnumeration()` supplies editable handles for
ordinary paragraphs. Use `ThisComponent.TextTables.getByIndex(0).getCellByName("A1").String`
for text in a table. `getCellByPosition(column, row)` uses zero-based physical
indexes after horizontal merging. Writer's column names run from A to Z, then
a to z, then AA, AB and so on. `Columns.Count` uses the first row. Get up to
4,096 visible cell names with `getCellNames()`. A vertical continuation still
has a `CellName` and negative `RowSpan`. Reading or writing its hidden text
raises 4605 because the editor only exposes its identifier.

Use a [Writer table cursor](https://api.libreoffice.org/docs/idl/ref/interfacecom_1_1sun_1_1star_1_1text_1_1XTextTableCursor.html)
to select and edit cells in a plain table. For example, this Basic macro merges
the first two cells and splits the result into two columns again.

```vb
Sub EditFirstRow
    Dim t As Object, c As Object
    Set t = ThisComponent.TextTables.getByIndex(0)
    Set c = t.createCursorByCellName("A1")
    If c.goRight(1, True) Then
        If c.RangeName = "A1:B1" Then
            If c.mergeRange() Then Call c.splitRange(1, False)
        End If
    End If
End Sub
```

`goLeft` and `goRight` wrap across rows. `goUp` and `goDown` require a uniform
grid. A move past the table stops at the edge and returns `False`. Use
`gotoStart`, `gotoEnd` or `gotoCellByName` to reposition the cursor. For a
single cell, `splitRange` takes the number of additional cells (1 to 62).
Pass `True` to add rows. A layout edit resets this cursor to the first
affected cell. Refresh other cursors after the edit.

Use `impressVbaHost` with
the PowerPoint presentation callbacks to access `ThisComponent.DrawPages` and
read or edit supported shape text. Page and shape indexes start at zero.
The Impress controller exposes the current slide and selected top-level shapes.
Supply `currentPage`, `setCurrentPage`, `selectedShapes` and `selectShape` callbacks
for view operations, with stable IDs if the editor rebuilds slide or shape objects.

On a supported Impress text shape, `createTextCursor()` selects characters with
`gotoStart`, `gotoEnd`, `goLeft` and `goRight`. Read `String` or apply
`CharWeight`, `CharPosture`, `CharUnderline` (none or single), `CharFontName`
and `CharHeight` to a nonempty selection. A text edit invalidates older cursors.
Check `getPropertyState("CharWeight")` before reading a mixed range. State 2
means the selection has different values, and reading the value directly raises
438 because the fallback depends on installed desktop fonts. A cursor covering
all the text can also update the shape's default style in a PowerPoint copy.

Writer text ranges, cursors and paragraphs expose `CharWeight`, `CharPosture`,
`CharFontName` and `CharHeight`. Use `com.sun.star.awt.FontWeight.NORMAL` or
`BOLD` and `com.sun.star.awt.FontSlant.NONE` or `ITALIC`. Mixed values read
as `Empty`. Use sizes from 1 to 1638 points in half-point increments.
At a cursor strictly inside a word or run of spaces, a font change applies to
that whole word or run. The editor uses the browser's word boundaries, which
can vary by language. At a boundary, the change applies to the next insertion
at that position. Up to 256 positions can hold pending font settings. A
document edit clears those settings. The editor's live selection stays put.

Use `ParaAdjust` with `com.sun.star.style.ParagraphAdjust` constants to align
Writer paragraphs. `ParaTopMargin` and `ParaBottomMargin` take hundredths of
a millimeter. The editor stores these values in twentieths of a point.
Both margin properties read as `Empty` if either varies. A Writer cursor that
ends at the start of the next paragraph includes that paragraph.

Writer supports literal searches within paragraphs through `createSearchDescriptor`,
`findFirst`, `findNext` and `findAll`. To replace text use `createReplaceDescriptor`
and `replaceAll`. Case-sensitive, whole-word and backward searches are available.
The host limits results to 256 matches and rejects regular expressions.

The optional native check in `src/core/scripts/basic-uno-acceptance.py` runs with
LibreOffice's Python and takes the matching soffice executable path. It compares
Calc, Writer and Impress object operations in new unsaved documents. Worker tests
exercise Basic source separately.

## Remaining features

What the VBA program has not reached is listed in the
[parity checklist](../project/parity-checklist.md#shared-layer-and-every-product): the products'
object models, UserForms, advanced debugging, and statements that would leave the sandbox (`Declare`,
`Shell`).
