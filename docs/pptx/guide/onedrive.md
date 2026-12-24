---
title: OneDrive integration
description: Connect every PowerPoint viewer binding to shared Office OneDrive storage, sharing and conflict recovery.
---

# OneDrive integration

Every PowerPoint framework package also accepts a custom storage provider through its
existing `storage` prop. See [provider-neutral integration and configuration](https://github.com/ChristopherVR/ooxml/blob/main/docs/suite/storage-integrations.md)
for `createStorageSession`, authentication/transport overrides, per-format merge handlers,
host conflict dialogs and explicit sharing choices.

PowerPoint uses the same optional `ooxml-core/embedding/onedrive` connection as Word, Excel and
Visio. The host supplies Microsoft authentication and verified item permissions. There is no
bundled Microsoft app registration, simulation service or simulated OneDrive demo.

For a step-by-step setup with screenshots (app registration, sign-in, a sharing-link box and a
complete React example), start with the [OneDrive quick start](https://github.com/ChristopherVR/ooxml/blob/main/docs/suite/onedrive-quickstart.md).
Every framework demo offers OneDrive under File > Open for trying it against your own OneDrive;
the quick start's "Try it in the PowerPoint demos" section explains the setup.

## File > Open places: `fileProviders`

Pass `fileProviders` (a list of `CloudFileProvider`, for example from `createOneDriveFileProvider`
in `ooxml-core/embedding/onedrive`) and the Open page lists **This device** plus one place per
provider. The prop is spelled the same in every binding: `fileProviders` (React, Angular input,
Svelte, vanilla option) and `:file-providers` (Vue).

```tsx
<PowerPointViewer content={bytes} canEdit fileProviders={[oneDriveProvider]} />
```

Edits someone else saved meanwhile are combined with yours on Save, without any option (see
[When someone else changed the file](#save-conflicts)). `maxMergeAttempts` (default 3) bounds the retries:

```ts
import { createOneDriveFileProvider } from 'ooxml-core/embedding/onedrive';

const oneDriveProvider = createOneDriveFileProvider({
	getAccessToken,
	canWrite,
	signIn,
});
```

A file opened from a place loads like any open (undo history reset, `onLoad` fires). The viewer then
uses that file's own storage for File > Save, Save As and recovery copies, instead of the `storage`
prop, and opens it read-only when the service does not allow editing; a `canEdit={false}` or
`readOnly` host stays read-only. This lasts until another document is loaded: a new presentation,
an open from this device or Recent, or new `content` from the host. A failed save shows the save
failed notice and the status bar keeps **Unsaved changes**.

## Account > Connected services

The same `fileProviders` also fill a **Connected services** section on **File > Account**, below the
profile, storage and sign-in cards. Each provider is a row with its account (name and email) and
**Connect** or **Disconnect**, which call the provider's own `signIn` and `signOut`; a provider
without `signOut` shows that its session is managed by your organization. The list follows the
provider's `subscribe`, so signing in from File > Open updates it. Without `fileProviders` nothing
extra appears, and the existing `accountAuth` sign-in card is unchanged. All five bindings render the
shared `office-ui-connected-services` element (as `pptx-ui-connected-services`) with translated labels.

The [complete Office integration guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/suite/onedrive-integration.md)
documents authentication, session storage, safe cloud copies, sharing roles/scopes, conflict
recovery and the reference for every package type.

```ts
import { createOneDriveClient, createOneDriveSession } from 'ooxml-core/embedding/onedrive';

const drive = createOneDriveClient({
	getAccessToken: () => microsoftSession.getGraphAccessToken(),
	canWrite: (file) => permissionService.canUpdate(file.driveId, file.itemId),
});
const opened = await drive.open(sharingLink);
const session = createOneDriveSession(drive, opened);
// Pass session.storage and opened.file.access === 'write' to the viewer.
```

The session and permission services in this sample are host integrations, not bundled objects.
Import the adapter as a direct `ooxml-core` dependency. `ooxml-ui/pptx/onedrive` remains only a
compatibility surface for the earlier PowerPoint-specific import.

## All five bindings

| Binding/package                | Open bytes                            | Restrict editing              | Export current PPTX               |
| ------------------------------ | ------------------------------------- | ----------------------------- | --------------------------------- |
| React, `pptx-react-viewer`     | `content={opened.bytes}`              | `canEdit={canEdit}`           | `await ref.current.getContent()`  |
| Vue, `pptx-vue-viewer`         | `:content="opened.bytes"`             | `:can-edit="canEdit"`         | `await viewer.value.getContent()` |
| Angular, `pptx-angular-viewer` | `[content]="opened.bytes"`            | `[canEdit]="canEdit"`         | `await viewer.getContent()`       |
| Svelte, `pptx-svelte-viewer`   | `source={opened.bytes}`               | `editable={canEdit}`          | `await viewer.getContent()`       |
| Vanilla, `pptx-vanilla-viewer` | `await viewer.loadFile(opened.bytes)` | `viewer.setEditable(canEdit)` | `await viewer.save()`             |

`canEdit` (`editable` in Svelte) means `opened.file.access === 'write'`. Unknown access remains read-only. Every binding
accepts `storage` as its existing prop/input/option. Assign `session.storage` to connect native
File Save to OneDrive. `onOpenFile` can open the host's sharing-link chooser; do not pass the
Microsoft sharing-page URL to a generic document source loader.

The viewer marks the deck saved only after `storage.save` resolves, and only when nothing was
edited while the upload was in flight; a rejected save keeps it unsaved. For a host-owned Save
button, export the current PPTX and call `session.save(bytes)`. Keep the
editor mounted and preserve undo history. Track edits made during upload separately from the
uploaded snapshot. Do not treat a native save method resolving as proof of success: some methods
report failures through `onError` and the notice stack. See [host-owned storage](/guide/host-owned-storage).

## Conflicts and sharing

A revision-only change can be retried once when the downloaded cloud bytes still equal the
loaded baseline. A genuine content conflict retains baseline, local and remote versions in
`OneDriveConflictError`. The viewer shows the
[conflict dialog](#save-conflicts); a host that calls `session.save` itself offers the choices, never
overwrites or reloads silently, and registers `mergePptxSnapshots` as the session's `merge` callback
(with `choices`). The session does not lock the file through the final upload commit.

Save As to a compatible native PPTX creates a separate cloud copy through session storage.
Exports to PPT/PPTM/PPSX or another format must not replace the original PPTX; keep them as an
explicit separate export workflow. A Share operation creates a link only after the user chooses
its view/edit role and scope. Sharing a OneDrive link does not connect a PowerPoint collaboration
room to Microsoft PowerPoint coauthoring.

See [integration testing](/guide/onedrive-testing) and the existing [format limitations](/guide/limitations).

## When someone else changed the file {#save-conflicts}

Save reads the newer version and combines both sets of changes with PowerPoint's own merger; you do not have to
register one for a file opened from a place or for `session.storage`. The editor then shows the combined
file with a new undo history and says so. Where both versions changed the same thing, nothing is saved yet
and a dialog asks: **Choose for each change**, **Save a copy**, **Discard my changes and open the latest version** (your version is downloaded first),
downloads of the whole versions, or **Keep editing**, which leaves the file unsaved.

Pass your own `mergers` or `merge` to the provider to replace the merger (hand `choices` on to it, or a
choice cannot apply), or `merge: false` to always ask. See
[the conflict dialog](https://github.com/ChristopherVR/ooxml/blob/main/docs/suite/onedrive-integration.md#the-conflict-dialog).
