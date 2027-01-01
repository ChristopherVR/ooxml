# Changelog

> **Release notes:** read [what's new across every OOXML package](https://christophervr.github.io/ooxml/releases/latest/),
> with pictures, or [every release post](https://christophervr.github.io/ooxml/releases/).

All notable changes to this viewer's packages, newest first. Each section names the packages
released that day; the full history of each package is in its own `CHANGELOG.md`
(`packages/<name>/`, `mcp/`, `server/`).

## 2027-01-01

_Releases: docx-viewer-mcp@2.6.1, docx-core@2.5.2, docx-react-viewer@2.14.3, docx-vue-viewer@2.14.3, docx-angular-viewer@2.14.3, docx-svelte-viewer@2.14.3, docx-solid-viewer@2.14.3, docx-vanilla-viewer@2.14.3_

## 2026-12-31

_Releases: docx-viewer-mcp@2.6.0, docx-core@2.5.1, docx-react-viewer@2.14.2, docx-vue-viewer@2.14.2, docx-angular-viewer@2.14.2, docx-svelte-viewer@2.14.2, docx-solid-viewer@2.14.2, docx-vanilla-viewer@2.14.2_

### Features

- **automation:** Create and review editable Office files over MCP ([8eb6da3](https://github.com/ChristopherVR/ooxml/commit/8eb6da36417fb31730807c8ef0a725e3bf1354a4))

### Documentation

- Refresh the Office overview and all 42 npm package pages ([fd0481b](https://github.com/ChristopherVR/ooxml/commit/fd0481b07cafee8171c2321ef4c375595783412e))
- Make editor quick starts work with strict TypeScript ([e2fc652](https://github.com/ChristopherVR/ooxml/commit/e2fc652beb8cad271997dd4b4672f6d743616094))

## 2026-12-28

_Releases: docx-react-viewer@2.14.1, docx-react-viewer@2.14.0, docx-vue-viewer@2.14.1, docx-vue-viewer@2.14.0, docx-angular-viewer@2.14.1, docx-angular-viewer@2.14.0, docx-svelte-viewer@2.14.1, docx-svelte-viewer@2.14.0, docx-solid-viewer@2.14.1, docx-solid-viewer@2.14.0, docx-vanilla-viewer@2.14.1, docx-vanilla-viewer@2.14.0_

### Features

- **docx:** Mark a host's spelling and grammar findings while typing ([f49f063](https://github.com/ChristopherVR/ooxml/commit/f49f063a1a43d762e70069879acd6df9a2203890))

### Testing

- **ui:** Read Svelte sources however they are wrapped ([5bd012f](https://github.com/ChristopherVR/ooxml/commit/5bd012f7cec19b97e1dc65d730b29d64edb913b8))

### Styling

- Format Svelte components with oxfmt 0.84 ([71fe811](https://github.com/ChristopherVR/ooxml/commit/71fe811861ecafdbf624e5a217b396c479554e3c))

## 2026-12-25

_Releases: docx-viewer-mcp@2.5.0, docx-core@2.5.0, docx-react-viewer@2.13.0, docx-vue-viewer@2.13.0, docx-angular-viewer@2.13.0, docx-svelte-viewer@2.13.0, docx-solid-viewer@2.13.0, docx-vanilla-viewer@2.13.0_

### Features

- **docx:** Expose live changes through every binding ([7ebc56e](https://github.com/ChristopherVR/ooxml/commit/7ebc56e799acef09ee6fb3c75dca894b74fc7761))

### Bug Fixes

- **ui:** Follow no storage set for the next file in word and excel ([6338e53](https://github.com/ChristopherVR/ooxml/commit/6338e5328608b8adbb34e4b429c5a290fc6ebd26))

## 2026-12-23

_Releases: docx-viewer-mcp@2.4.2, docx-core@2.4.0, docx-core@2.3.1, docx-react-viewer@2.12.0, docx-react-viewer@2.11.0, docx-vue-viewer@2.12.0, docx-vue-viewer@2.11.0, docx-angular-viewer@2.12.0, docx-angular-viewer@2.11.0, docx-svelte-viewer@2.12.0, docx-svelte-viewer@2.11.0, docx-solid-viewer@2.12.0, docx-solid-viewer@2.11.0, docx-vanilla-viewer@2.12.0, docx-vanilla-viewer@2.11.0_

### Features

- **docx:** Delete empty comment parts, let personal data be saved ([1d1fcd0](https://github.com/ChristopherVR/ooxml/commit/1d1fcd0652abec4a5001407329421ab3a471e39d))
- **docx:** Draw linked pictures where the host allows it ([4d11692](https://github.com/ChristopherVR/ooxml/commit/4d11692f5edae39c1e67ce5e703b56bb8b032b89))
- **docx:** Update included text and pictures from host files ([da736c9](https://github.com/ChristopherVR/ooxml/commit/da736c9fa0694536af2c4a9b820ad5f1d1ee6fe4))
- **docx:** Add japanese and korean ([a5e2876](https://github.com/ChristopherVR/ooxml/commit/a5e2876266610a8a20f654ba4c4d6214e62bc327))

### Bug Fixes

- **docx:** Ask before opening over unsaved changes ([8f0370e](https://github.com/ChristopherVR/ooxml/commit/8f0370ec16b7fac1f5ea999e2e37abf93a2c5f9b))
- **docx:** Show that a co-author's content was left out ([e2951ea](https://github.com/ChristopherVR/ooxml/commit/e2951ea03b37d7708e39d74c629f61b6e9d8ff3b))
- **docx:** Look for unsavable shared drawings within a time limit ([5aa7f8f](https://github.com/ChristopherVR/ooxml/commit/5aa7f8f410d52705d35c9ace09fd5fcad5f3e26d))

### Documentation

- **docx:** Name protectionUser in the Word package readmes ([0ddb2a2](https://github.com/ChristopherVR/ooxml/commit/0ddb2a2d20f7927637995e6672e4d140c1621c69))
- **docx:** Describe the notices of a shared document ([89d51ea](https://github.com/ChristopherVR/ooxml/commit/89d51ea92ff14cba95b72234643a1e0b599162f5))

### Testing

- Load the document tools before the binding tests ([219d243](https://github.com/ChristopherVR/ooxml/commit/219d2433d9f1a6ec1b5ef944b52b30e7c4754882))

### Chores

- Merge main into the parity work ([109abe2](https://github.com/ChristopherVR/ooxml/commit/109abe29a3f445c98c101d6e0a85dcde9cf63b87))

## 2026-12-22

_Releases: docx-react-viewer@2.10.1, docx-vue-viewer@2.10.1, docx-angular-viewer@2.10.1, docx-svelte-viewer@2.10.1, docx-solid-viewer@2.10.1, docx-vanilla-viewer@2.10.1_

### Bug Fixes

- **docx:** Ask before opening over unsaved changes ([7dcc100](https://github.com/ChristopherVR/ooxml/commit/7dcc100fcbe7e4d3b36e297935a6757124093ea0))
- **docx:** Show that a co-author's content was left out ([ab75a47](https://github.com/ChristopherVR/ooxml/commit/ab75a4792d13f44733e94a3c29f3e192feed34d9))
- **docx:** Save a shared document without a drawing that fails ([e23c80d](https://github.com/ChristopherVR/ooxml/commit/e23c80d95f3ab216953451548baed54705f6f416))

### Dependencies

- **deps:** Bump the angular group with 7 updates ([7a647e5](https://github.com/ChristopherVR/ooxml/commit/7a647e530b773ddab8e0805c275f19b9d1e79ac7))

### Chores

- **deps-dev:** Bump @types/react ([eb855e3](https://github.com/ChristopherVR/ooxml/commit/eb855e30bbdede7e9c66c4b2be2a1c9b8ba3a3e8))

## 2026-12-21

_Releases: docx-viewer-mcp@2.4.1_

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 27 updates ([15b64a7](https://github.com/ChristopherVR/ooxml/commit/15b64a797e8926d8f6631ecc86aa2f3ec5aae743))

## 2026-12-20

_Releases: docx-react-viewer@2.10.0, docx-vue-viewer@2.10.0, docx-angular-viewer@2.10.0, docx-svelte-viewer@2.10.0, docx-solid-viewer@2.10.0, docx-vanilla-viewer@2.10.0_

### Features

- **docx:** Share host clock formats across layout and field updates ([621616e](https://github.com/ChristopherVR/ooxml/commit/621616e60b82e5199c3978819b401b1d5856a3eb))

## 2026-12-19

_Releases: docx-viewer-mcp@2.4.0, docx-core@2.3.0, docx-react-viewer@2.9.0, docx-vue-viewer@2.9.0, docx-angular-viewer@2.9.0, docx-svelte-viewer@2.9.0, docx-solid-viewer@2.9.0, docx-vanilla-viewer@2.9.0_

### Features

- **docx:** Follow the editor state and lifecycle in every binding ([630dc6d](https://github.com/ChristopherVR/ooxml/commit/630dc6d0ecc96e588311bf7352d8a683c612d2c2))
- **docx:** Add sharing, page defaults and assistant hooks for Word ([feda923](https://github.com/ChristopherVR/ooxml/commit/feda923bd8e09acad8c0e6467f691cd4f184ae5d))
- **docx:** Give every binding the editor's lifecycle handle and events ([280ca54](https://github.com/ChristopherVR/ooxml/commit/280ca54e0d53efbbc07ab6db598d259b5b621a70))
- **docx:** Add a signal-based Angular Word editor component ([00ac498](https://github.com/ChristopherVR/ooxml/commit/00ac4989f14295e5c94f4c8123ed6d53fe6ce05a))

### Bug Fixes

- **docx:** Keep private package names out of the svelte package ([a1a2ae5](https://github.com/ChristopherVR/ooxml/commit/a1a2ae5dc3a0c7a2b0ec8c9e25644beed7752d0d))
- **ui:** Let signal angular components compile ahead of time ([0b9ba95](https://github.com/ChristopherVR/ooxml/commit/0b9ba95c568a758481a7f2593e026252b0175859))
- **docx:** Follow building blocks and publish untracked in Svelte ([f9ac434](https://github.com/ChristopherVR/ooxml/commit/f9ac43414c844acf489bc8524edeed525aba14af))

### Performance

- **ui:** Split the angular, state and teams block helpers out ([f217641](https://github.com/ChristopherVR/ooxml/commit/f217641b22d9d93cef8d13934c5f6114af40c156))

### Documentation

- Point changelog migration links at the release folders ([177d180](https://github.com/ChristopherVR/ooxml/commit/177d1801c577ea9ebcd7b40551c412f0e8b68933))
- Document the Word bindings' handle, events and state per framework ([4a91ced](https://github.com/ChristopherVR/ooxml/commit/4a91ced65cd183576ba12de8bce2cbe9c54b001e))
- Document the Word bindings' state accessors and lifecycle slots ([6c2fb1b](https://github.com/ChristopherVR/ooxml/commit/6c2fb1b0d4bd3e6ee419500c07a9f457785a72f3))
- **docx:** Say that a solid handle throws once the editor unmounts ([a3d3e9c](https://github.com/ChristopherVR/ooxml/commit/a3d3e9ce117083b291c11de110659e0978a31461))
- **docx:** Document collaboration, defaults and the assistant ([3d5d361](https://github.com/ChristopherVR/ooxml/commit/3d5d361660ac5281918411a3a0f7d0ed597d21cf))

### Testing

- **docx:** Settle the lazy locale import before angular teardown ([6eb53c1](https://github.com/ChristopherVR/ooxml/commit/6eb53c10a7e5cedfdfaaa441a7bc19c8f3fc4a97))
- Wait longer for code the binding features load on first use ([5b3725e](https://github.com/ChristopherVR/ooxml/commit/5b3725e0b561c816bba57abd5ac8ed40ac16df73))

## 2026-12-16

_Releases: docx-react-viewer@2.8.0, docx-vue-viewer@2.8.0, docx-angular-viewer@2.8.0, docx-svelte-viewer@2.8.0, docx-solid-viewer@2.8.0, docx-vanilla-viewer@2.8.0_

### Features

- **docx:** Let hosts allow run formatting inside content-locked controls ([d55ccca](https://github.com/ChristopherVR/ooxml/commit/d55ccca2e19e29b2aa4595a19d4cffdcdf267491))

### Bug Fixes

- **docx:** Format fields in content-locked controls, never hidden text ([b0b8f6b](https://github.com/ChristopherVR/ooxml/commit/b0b8f6b1c60cdefe17a9d300c971a3b38b2e238b))

### Dependencies

- **deps:** Bump the angular group across 1 directory with 8 updates ([49572ad](https://github.com/ChristopherVR/ooxml/commit/49572ada61a1c0b541d73f00050406578898eaea))

## 2026-12-13

_Releases: docx-viewer-mcp@2.3.0, docx-react-viewer@2.7.0, docx-vue-viewer@2.7.0, docx-angular-viewer@2.7.0, docx-svelte-viewer@2.7.0, docx-solid-viewer@2.7.0, docx-vanilla-viewer@2.7.0_

### Features

- **automation:** List and remove word fields whose result spans blocks ([ae5d377](https://github.com/ChristopherVR/ooxml/commit/ae5d3779097d0116e9698a0a00a88ae7f1383af8))
- **docx:** Draw one decoration box per line, or one block box ([06b0ae5](https://github.com/ChristopherVR/ooxml/commit/06b0ae545c9fd7868dd954cdabe20312a3dfb1d8))

## 2026-12-11

_Releases: docx-react-viewer@2.6.0, docx-vue-viewer@2.6.0, docx-angular-viewer@2.6.0, docx-svelte-viewer@2.6.0, docx-solid-viewer@2.6.0, docx-vanilla-viewer@2.6.0_

### Features

- **docx:** Shade the content controls a reader can type in ([04d1740](https://github.com/ChristopherVR/ooxml/commit/04d1740488bfa8769ade5e69a50e71f7c5ca21d2))
- **docx:** Report the selection in automation positions ([2b31dcd](https://github.com/ChristopherVR/ooxml/commit/2b31dcd6cf061113161652a131e2cd165ee2d6b3))
- **docx:** Add field shading and host decorations to the editor ([76d4809](https://github.com/ChristopherVR/ooxml/commit/76d48091294c572026ec3bc45928a4220ec834d4))

### Bug Fixes

- **docx:** Follow the header and footer cue option while a story is open ([6ce50b3](https://github.com/ChristopherVR/ooxml/commit/6ce50b312c87ec8148fb0531cbf447e5bf46c69e))
- **pdf:** Embed fonts a host passes as WOFF 1.0 ([b2b3182](https://github.com/ChristopherVR/ooxml/commit/b2b31828d2d2eb9075c14401abecf9a535a17d3d))
- **docx:** Keep another reviewer's change when resolving a tracked row ([444e607](https://github.com/ChristopherVR/ooxml/commit/444e6077b1439be83c652e86f1a76d15038e1d93))
- **docx:** Keep forced Track Changes recording in rooms and stories ([c96c573](https://github.com/ChristopherVR/ooxml/commit/c96c5731941d88a709ed252d48b3005958dd9e34))

### Testing

- **docx:** Cover the comment resolve policy in the editor ([8d5b838](https://github.com/ChristopherVR/ooxml/commit/8d5b838059781d8d1345640670e3fcb806018626))

## 2026-12-10

_Releases: docx-viewer-mcp@2.2.0, docx-react-viewer@2.5.0, docx-vue-viewer@2.5.0, docx-angular-viewer@2.5.0, docx-svelte-viewer@2.5.0, docx-solid-viewer@2.5.0, docx-vanilla-viewer@2.5.0_

### Features

- **automation:** Add word paragraph insert, delete and run split tools ([6b33d4e](https://github.com/ChristopherVR/ooxml/commit/6b33d4e75d7dd1f1b4a917044883440440f8030d))
- **automation:** Add word content control authoring tools ([ddf28c7](https://github.com/ChristopherVR/ooxml/commit/ddf28c7c1321e961b336b49228637b342d3ada10))
- **automation:** Add word custom xml part tools ([e15ceb3](https://github.com/ChristopherVR/ooxml/commit/e15ceb388f4c6e216555e79a213c6f179653bf8d))
- **automation:** Add a word tool to format runs ([8caf6ad](https://github.com/ChristopherVR/ooxml/commit/8caf6ad3a4f828404a0f7b5b64cbc535d4a994f5))
- **automation:** Add word tools to accept tracked changes and turn tracking off ([4553a47](https://github.com/ChristopherVR/ooxml/commit/4553a47063dd6323528b81d40ec216abfb524378))
- **automation:** Add a word tool to save a document as pdf ([60d4e12](https://github.com/ChristopherVR/ooxml/commit/60d4e122510392fc6254b21e61e525a561d906a0))
- **automation:** Reach headers, footers, notes and text boxes in the word run tools ([f887ce9](https://github.com/ChristopherVR/ooxml/commit/f887ce9c0a3e614a5e83fb6fce7cee2231fe8f47))
- **automation:** Accept a word template as input to the file tools ([02330e3](https://github.com/ChristopherVR/ooxml/commit/02330e3065a047cc5e07228a308c56ba1ee4d22c))
- **automation:** Add word tools to find text and list fields ([a81caa9](https://github.com/ChristopherVR/ooxml/commit/a81caa9387d95890d6e0aa8d340877c454354cef))
- **automation:** Add word tools to insert and remove fields ([c3d6eeb](https://github.com/ChristopherVR/ooxml/commit/c3d6eeb258ee000fc9c50896f991130f445fd9b0))
- **automation:** Add a word tool to delete a run of paragraphs ([62f044d](https://github.com/ChristopherVR/ooxml/commit/62f044d5e9b460d1407499bee3eac9480af36d96))
- **automation:** Wrap a word table row in a content control ([9104dd5](https://github.com/ChristopherVR/ooxml/commit/9104dd51bad4cf49e6117f58260524ff76a74471))
- **automation:** Nest content controls in the word wrap tool ([a047372](https://github.com/ChristopherVR/ooxml/commit/a0473722eb49a4531742832cce06e94ea06eb04d))
- **automation:** Export a word template to pdf ([f781788](https://github.com/ChristopherVR/ooxml/commit/f7817880e8c7e969f051b473c85c53f213ba25a0))
- **docx:** Atomic fields and a field-select event for hosts ([edfffef](https://github.com/ChristopherVR/ooxml/commit/edfffefc57004a652d42b77d45525ed1d2fc21c5))

### Bug Fixes

- **automation:** Reuse the control chain helper and drop the nesting claim ([#1002](https://github.com/ChristopherVR/ooxml/issues/1002)) ([c6c656b](https://github.com/ChristopherVR/ooxml/commit/c6c656b6ab0ec361ce45bf7b0db1bfef7fce9d41))
- **automation:** Refuse outside fields in any word spelling ([#1001](https://github.com/ChristopherVR/ooxml/issues/1001)) ([60afa05](https://github.com/ChristopherVR/ooxml/commit/60afa053be5ecf2c4e23d3235a161c22e14ff2a5))
- **xlsx:** Preserve print titles with continuous page numbers ([465636b](https://github.com/ChristopherVR/ooxml/commit/465636b2418e0f7fc990246a214cd2111c768c7a))

### Documentation

- **docx:** Say which font files the pdf export embeds ([ca77ecf](https://github.com/ChristopherVR/ooxml/commit/ca77ecfd14ad21887f73ea8373e6b84ac9e4e8dd))

### Styling

- **docs:** Format the word mcp tool table ([#1081](https://github.com/ChristopherVR/ooxml/issues/1081)) ([6273ffc](https://github.com/ChristopherVR/ooxml/commit/6273ffcb65ff05efc5b07eab83ff67ab85ea071d))

### Dependencies

- **deps:** Bump the angular group with 6 updates ([e7f353e](https://github.com/ChristopherVR/ooxml/commit/e7f353ee06a8887132444975f5f19f8ebcdafdc0))

## 2026-12-06

_Releases: docx-react-viewer@2.4.1, docx-vue-viewer@2.4.1, docx-angular-viewer@2.4.1, docx-svelte-viewer@2.4.1, docx-solid-viewer@2.4.1, docx-vanilla-viewer@2.4.1_

### Bug Fixes

- **viewers:** Clear the viewer lint errors on main ([b4f17eb](https://github.com/ChristopherVR/ooxml/commit/b4f17eb89774597a1b0be52664a3bbb25107a53e))

### Testing

- **docx:** Wait for localized ribbon imports before teardown ([55d134a](https://github.com/ChristopherVR/ooxml/commit/55d134a57080d33fade594ff178960ac725844ed))

## 2026-12-05

_Releases: docx-viewer-mcp@2.1.0, docx-core@2.2.0, docx-react-viewer@2.4.0, docx-vue-viewer@2.4.0, docx-angular-viewer@2.4.0, docx-svelte-viewer@2.4.0, docx-solid-viewer@2.4.0, docx-vanilla-viewer@2.4.0_

### Documentation

- Group the root docs by product ([c3f0193](https://github.com/ChristopherVR/ooxml/commit/c3f019334e159dd2f029239fb4d456bfe1fa6c3a))
- Move the viewer sites into docs/<product> ([307cb77](https://github.com/ChristopherVR/ooxml/commit/307cb77907807312f7885c7bf01a2fb7b26ba2d5))

## 2026-12-01

_Releases: docx-react-viewer@2.3.1, docx-vue-viewer@2.3.1, docx-angular-viewer@2.3.1, docx-svelte-viewer@2.3.1, docx-solid-viewer@2.3.1, docx-vanilla-viewer@2.3.1_

### Bug Fixes

- **ui:** Expose load limits in word, excel and visio bindings ([943fdc2](https://github.com/ChristopherVR/ooxml/commit/943fdc2288e6b81dbaab48389fff181ae5b55044))

### Testing

- **docx:** Check svelte collaboration wiring by property ([58c8e8a](https://github.com/ChristopherVR/ooxml/commit/58c8e8adc8a8bf765a093d0f8b36ea1844a87159))

### Chores

- **deps-dev:** Bump the types group across 1 directory with 2 updates ([88ee234](https://github.com/ChristopherVR/ooxml/commit/88ee2341b052787ce76d6dad83d478c9d32e7f75))
- **deps-dev:** Merge the type definition updates ([#495](https://github.com/ChristopherVR/ooxml/issues/495)) ([7267463](https://github.com/ChristopherVR/ooxml/commit/72674639d16814fc077118506200e3a28a8ac901))

## 2026-11-30

_Releases: docx-react-viewer@2.3.0, docx-vue-viewer@2.3.0, docx-angular-viewer@2.3.0, docx-svelte-viewer@2.3.0, docx-solid-viewer@2.3.0, docx-vanilla-viewer@2.3.0_

### Features

- **docx:** Expose the tracked changes display mode ([70ffc85](https://github.com/ChristopherVR/ooxml/commit/70ffc85e7f48283fa6d3907a3f2725a7f27c3347))

## 2026-11-29

_Releases: docx-react-viewer@2.2.0, docx-vue-viewer@2.2.0, docx-angular-viewer@2.2.0, docx-svelte-viewer@2.2.0, docx-solid-viewer@2.2.0, docx-vanilla-viewer@2.2.0_

### Features

- **ui:** Take host font files in word, excel, powerpoint and visio ([1f3ded8](https://github.com/ChristopherVR/ooxml/commit/1f3ded8d8b79fa32e306aec477781a0bc99e0253))

## 2026-11-28

_Releases: docx-core@2.1.0, docx-react-viewer@2.1.1, docx-vue-viewer@2.1.1, docx-angular-viewer@2.1.1, docx-svelte-viewer@2.1.1, docx-solid-viewer@2.1.1, docx-vanilla-viewer@2.1.1_

### Features

- **docx:** Export headless merge field filling from the docx entry ([ed49c54](https://github.com/ChristopherVR/ooxml/commit/ed49c541168e6e03e8b2cd6cbd3d7a13af5006ee))
- **docx:** Fill content control templates headlessly ([b1fdc6d](https://github.com/ChristopherVR/ooxml/commit/b1fdc6d77953f85b39caf5c3a1e631e8a5ee800a))

### Documentation

- Show the products in use in animated readme pictures ([9e5ec7c](https://github.com/ChristopherVR/ooxml/commit/9e5ec7c78d005042d2c3c23f24cccb912d036e3b))

## 2026-11-27

<!-- release-notes: 2.5 -->

_Releases: docx-viewer-mcp@2.0.1, docx-core@2.0.1, docx-react-viewer@2.1.0, docx-vue-viewer@2.1.0, docx-angular-viewer@2.1.0, docx-svelte-viewer@2.1.0, docx-solid-viewer@2.1.0, docx-vanilla-viewer@2.1.0_

Every Word package is released with `ooxml-core` 2.5.0 and `ooxml-ui` 2.5.0: the six bindings move to 2.1.0, and `docx-core` and `docx-viewer-mcp` to 2.0.1. The bindings mount the 2.5 Word editor, with the Mailings, Design, References, Draw and Equation tabs, Read Mode, Outline, Web Layout and Focus, Quick Parts, Signature Line and Sign, Online Video, the Table Design and Layout tabs and the Arrange group, and they take the new optional props `onlineVideoHosts`, `onlineVideoSearch`, `buildingBlocksStore` and `documentSigner`, each off until you set it. Line wrapping, contextual spacing (#359) and multiple line spacing (#360) now lay out as Word 16 does, and the headless mail merge and Save as PDF in Node are in `ooxml-core/docx/mail-merge` and `ooxml-core/docx/pdf-export`. The bindings' 2.1.0 was prepared on 2026-11-26 but never published; its changes are part of this release. Upgrade every OOXML package together; the [migration guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5/migration.md#word-view-modes-have-six-values) covers the six view modes, the Insert ribbon order and the new host services.

**[Introducing OOXML 2.5](https://christophervr.github.io/ooxml/releases/2.5/)** tells the story of this release. Every change to Word is listed in [the release notes](https://christophervr.github.io/ooxml/releases/2.5/#changes-word) ([Markdown on GitHub](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.5.md#changes-word)).

### Packages

- [`docx-viewer-mcp` 2.0.1](mcp/CHANGELOG.md)
- [`docx-core` 2.0.1](packages/core/CHANGELOG.md)
- [`docx-react-viewer` 2.1.0](packages/react/CHANGELOG.md)
- [`docx-vue-viewer` 2.1.0](packages/vue/CHANGELOG.md)
- [`docx-angular-viewer` 2.1.0](packages/angular/CHANGELOG.md)
- [`docx-svelte-viewer` 2.1.0](packages/svelte/CHANGELOG.md)
- [`docx-solid-viewer` 2.1.0](packages/solid/CHANGELOG.md)
- [`docx-vanilla-viewer` 2.1.0](packages/vanilla/CHANGELOG.md)
- Released with them: [`ooxml-core` 2.5.0](../../src/core/CHANGELOG.md) and [`ooxml-ui` 2.5.0](../../src/ui/CHANGELOG.md)

## 2026-11-21

<!-- release-notes: 2.0 -->

_Releases: docx-core@2.0.0, docx-react-viewer@2.0.0, docx-vue-viewer@2.0.0, docx-angular-viewer@2.0.0, docx-svelte-viewer@2.0.0, docx-solid-viewer@2.0.0, docx-vanilla-viewer@2.0.0, docx-viewer-mcp@2.0.0_

Every Word package moves to 2.0.0 on the same day, with `ooxml-core` and `ooxml-ui` 2.0.0. Word documents are safer to open from untrusted sources and faster to save, a signed document shows whether its signature actually verifies, text boxes and header drawings are drawn as Word draws them, and keyboard, screen reader and forced-colours use are checked in a real browser before every release. The framework bindings keep their props, events and handles. Upgrade every OOXML package together; the [migration guide](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.0/migration.md) has the before and after for each breaking change.

**[Introducing OOXML 2.0](https://christophervr.github.io/ooxml/releases/2.0/)** tells the story of this release. Every change to Word is listed in [the release notes](https://christophervr.github.io/ooxml/releases/2.0/#changes-word) ([Markdown on GitHub](https://github.com/ChristopherVR/ooxml/blob/main/docs/releases/2.0.md#changes-word)).

### Package changelogs

- [`docx-core` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/packages/core/CHANGELOG.md)
- [`docx-react-viewer` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/packages/react/CHANGELOG.md)
- [`docx-vue-viewer` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/packages/vue/CHANGELOG.md)
- [`docx-angular-viewer` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/packages/angular/CHANGELOG.md)
- [`docx-svelte-viewer` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/packages/svelte/CHANGELOG.md)
- [`docx-solid-viewer` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/packages/solid/CHANGELOG.md)
- [`docx-vanilla-viewer` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/packages/vanilla/CHANGELOG.md)
- [`docx-viewer-mcp` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/viewers/docx/mcp/CHANGELOG.md)
- Released with them: [`ooxml-core` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/src/core/CHANGELOG.md) and [`ooxml-ui` 2.0.0](https://github.com/ChristopherVR/ooxml/blob/main/src/ui/CHANGELOG.md)

## 2026-11-13

_Releases: docx-core@1.1.2, docx-react-viewer@1.4.0, docx-vue-viewer@1.4.0, docx-angular-viewer@1.4.0, docx-svelte-viewer@1.4.0, docx-solid-viewer@1.4.0, docx-vanilla-viewer@1.4.0_

### Features

- **docx:** Expose read aloud through the building blocks ([01dc2ed](https://github.com/ChristopherVR/ooxml/commit/01dc2edb2618a74273841147670dd2fd4976b128))
- **docx:** Export the read aloud result types ([d33509f](https://github.com/ChristopherVR/ooxml/commit/d33509f5fbcd68d94c6e600c6b94cd0ad9b1fcba))
- **docx:** Make read aloud stop on edit configurable ([cf73e1b](https://github.com/ChristopherVR/ooxml/commit/cf73e1bf4165f7244b336939f09c711a0f2c8cf4))

### Documentation

- Correct outdated statements across the repository ([6ea98f5](https://github.com/ChristopherVR/ooxml/commit/6ea98f59c35894f7c2dc3e1037d82b17a482a80c))

## 2026-11-06

_Releases: docx-core@1.1.1, docx-react-viewer@1.3.1, docx-vue-viewer@1.3.1, docx-angular-viewer@1.3.1, docx-svelte-viewer@1.3.1, docx-solid-viewer@1.3.1, docx-vanilla-viewer@1.3.1_

### Documentation

- Disclose every outbound request in PRIVACY.md ([eb1810b](https://github.com/ChristopherVR/ooxml/commit/eb1810bd3dd1ede67a8c4872f3fe5daa64472fe1))

## 2026-11-05

_Releases: docx-react-viewer@1.3.0, docx-vue-viewer@1.3.0, docx-angular-viewer@1.3.0, docx-svelte-viewer@1.3.0, docx-solid-viewer@1.3.0, docx-vanilla-viewer@1.3.0_

### Features

- **docx:** Forward fileProviders through every binding ([cb585af](https://github.com/ChristopherVR/ooxml/commit/cb585af52665b172455ba592e74dae71a67c8c91))
- **ui:** Expose openCloudFile on the word, excel and visio bindings ([b4837c7](https://github.com/ChristopherVR/ooxml/commit/b4837c76398c125755458861ce62679d7c179003))

## 2026-11-04

_Releases: docx-viewer-mcp@1.1.0, docx-core@1.1.0, docx-react-viewer@1.2.0, docx-vue-viewer@1.2.0, docx-angular-viewer@1.2.0, docx-svelte-viewer@1.2.0, docx-solid-viewer@1.2.0, docx-vanilla-viewer@1.2.0_

### Features

- **embedding:** Connect office products to shared onedrive storage ([b8620c1](https://github.com/ChristopherVR/ooxml/commit/b8620c13a4903aa27fed365d113153cad76ed29f))
- **docx:** Name and save an opened .doc as .docx in the editor ([ac29dc4](https://github.com/ChristopherVR/ooxml/commit/ac29dc49f2762ea480a3d0655a4fe0d63325b752))

### Bug Fixes

- **docx:** Keep saving a legacy .doc as .doc and add saveDocx ([2e91700](https://github.com/ChristopherVR/ooxml/commit/2e91700191d72b0116def67da6a328b7344b99f8))

### Dependencies

- **deps:** Bump the angular group with 8 updates ([b233fe0](https://github.com/ChristopherVR/ooxml/commit/b233fe0bd00783876e01b5f0c7488a8f9e139fe6))
- **deps:** Merge angular dependency updates ([#234](https://github.com/ChristopherVR/ooxml/issues/234)) ([5c642cf](https://github.com/ChristopherVR/ooxml/commit/5c642cf7e6fc39265778fb062e4b13772af47a8e))

## 2026-11-03

_Releases: docx-viewer-mcp@1.0.1_

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 22 updates ([8e60b14](https://github.com/ChristopherVR/ooxml/commit/8e60b14e1d8ee3a1cb507670caa15a611632ef26))
- **deps:** Merge production dependency updates ([#236](https://github.com/ChristopherVR/ooxml/issues/236)) ([7eb137b](https://github.com/ChristopherVR/ooxml/commit/7eb137b03906ded043ce0e4adf83e01fcdaa44a9))

## 2026-10-29

_Releases: docx-viewer-mcp@1.0.0, docx-core@1.0.0, docx-react-viewer@1.1.2, docx-vue-viewer@1.1.2, docx-angular-viewer@1.1.2, docx-svelte-viewer@1.1.2, docx-solid-viewer@1.1.2, docx-vanilla-viewer@1.1.2_

### Features

- **docx:** Commit docx-core and docx-viewer-mcp to a stable 1.0 api ([7aef089](https://github.com/ChristopherVR/ooxml/commit/7aef089212f2c496360a0ec1cca4b1831d8d0771))

## 2026-10-23

_Releases: docx-react-viewer@1.1.1, docx-vue-viewer@1.1.1, docx-angular-viewer@1.1.1, docx-svelte-viewer@1.1.1, docx-solid-viewer@1.1.1, docx-vanilla-viewer@1.1.1_

### Refactor

- **docx:** Build the Word bindings on ooxml-ui/bindings ([90e8131](https://github.com/ChristopherVR/ooxml/commit/90e81310800081ad484e93a3bab25806a07bc3e4))

### Documentation

- **docs:** Describe word smartart editing and its limits ([7a1ef43](https://github.com/ChristopherVR/ooxml/commit/7a1ef43c5bc0ba910b0f2468516e3d3578158605))
- Describe wave 6 chart and smartart editing in word and excel ([d212908](https://github.com/ChristopherVR/ooxml/commit/d212908f59be7f5da51ce5347b23a665e4cedb08))

### Other

- Shared binding kit (wave6-1) ([98ab396](https://github.com/ChristopherVR/ooxml/commit/98ab396a11b31675c0266acd5242060412642bd3))
- Word SmartArt editing (wave6-13) ([751ba15](https://github.com/ChristopherVR/ooxml/commit/751ba157ca578e8ff6b57371a243180101ed562e))
- Word and Excel docs for wave 6 (docs6-4) ([da0f3e8](https://github.com/ChristopherVR/ooxml/commit/da0f3e83c59b8ff55104bd852cf46fa052c587b5))

## 2026-10-22

_Releases: docx-viewer-mcp@0.3.0, docx-core@0.3.0, docx-react-viewer@1.1.0, docx-react-viewer@1.0.0, docx-vue-viewer@1.1.0, docx-vue-viewer@1.0.1, docx-vue-viewer@1.0.0, docx-angular-viewer@1.1.0, docx-angular-viewer@1.0.1, docx-angular-viewer@1.0.0, docx-svelte-viewer@1.1.0, docx-svelte-viewer@1.0.1, docx-svelte-viewer@1.0.0, docx-solid-viewer@1.1.0, docx-solid-viewer@1.0.1, docx-solid-viewer@1.0.0, docx-vanilla-viewer@1.1.0, docx-vanilla-viewer@1.0.1, docx-vanilla-viewer@1.0.0_

### Features

- **docx:** Add navigation, status and full toolbar blocks to bindings ([d3ff60f](https://github.com/ChristopherVR/ooxml/commit/d3ff60f9c90291d11d7ff59b8ffcea96dc9bc464))
- **docx:** Route save and open through host-owned storage ([ec27cd2](https://github.com/ChristopherVR/ooxml/commit/ec27cd28c4f594446e08b60ab05db2b64b72c683))
- **docx:** Forward file, review and ribbon events through every binding ([feac0f1](https://github.com/ChristopherVR/ooxml/commit/feac0f1de2287f9549209c1b35c4b76bbe944257))
- **docx:** Take the shared customization contract in <docx-editor> ([65f05d3](https://github.com/ChristopherVR/ooxml/commit/65f05d3d70cc28e6633f300fb4758aca7ba34184))
- **embedding:** Land the host customization, read-only and storage contracts ([822a6a0](https://github.com/ChristopherVR/ooxml/commit/822a6a073840b9e9d1671476542322b28332dc42))
- **docx:** Take the shared collaboration contract in <docx-editor> ([58e5caa](https://github.com/ChristopherVR/ooxml/commit/58e5caa1103f2129b32976cf1def24ebd031cad9))
- **docx:** Make the building blocks read-only unless canEdit is true ([f4f4227](https://github.com/ChristopherVR/ooxml/commit/f4f4227e43b8b6f9463f0b81fc23a925cb62dc01))

### Bug Fixes

- **docx:** Forward readOnly only when the prop changes ([fb2b324](https://github.com/ChristopherVR/ooxml/commit/fb2b3245789ffb8b05f93cd046d0beb397916b44))
- **docx:** Report read-only with the lock and host switch ([735fb0d](https://github.com/ChristopherVR/ooxml/commit/735fb0d78ff18dc71eeeb83db2a76f26e423ba30))
- **docx:** Honour find: false in Ctrl+F and the shortcut help ([f38d2fa](https://github.com/ChristopherVR/ooxml/commit/f38d2fae33cad0444e201ab99635d56a985c9b26))
- **docx:** Name the toolbar openers apart from the host options ([d5bc691](https://github.com/ChristopherVR/ooxml/commit/d5bc691e2aaa946147e55edf590a61f64c7a671a))

### Refactor

- **mcp:** Register every format's tools through core automation ([9a28bfa](https://github.com/ChristopherVR/ooxml/commit/9a28bfa684167472fff27f04a371c37d494a5fd5))

### Documentation

- **docx:** Document the building blocks and list them in the sidebar ([4b98e67](https://github.com/ChristopherVR/ooxml/commit/4b98e671c708d3e5ea286bd4797e29d88bfe1303))
- Align the building-block pages with the code ([37ab0f6](https://github.com/ChristopherVR/ooxml/commit/37ab0f6b89ff2a9a9ec14ace28bf320af01ff03a))
- **docx:** Add canEdit notes and reconcile the work trackers ([cf5fbff](https://github.com/ChristopherVR/ooxml/commit/cf5fbffd26822f78b327104f00d0ded6f13a9ef0))

### Testing

- **docx:** Assert the binding customization state inline ([e83b995](https://github.com/ChristopherVR/ooxml/commit/e83b995ee36701cd6c6842e04a2dba3589897c43))

### Other

- Integrate the customization contract into host storage ([629554b](https://github.com/ChristopherVR/ooxml/commit/629554b3030728bfe16e11ac8ae5b2530bb28a17))
- Bring origin/main into the embedding work ([a3711a1](https://github.com/ChristopherVR/ooxml/commit/a3711a14049a2cd11b994e76eafec039db2dc2de))

## 2026-10-21

_Releases: docx-viewer-mcp@0.2.0, docx-core@0.2.0, docx-react-viewer@0.6.0, docx-vue-viewer@0.6.0, docx-angular-viewer@0.6.0, docx-svelte-viewer@0.6.0, docx-solid-viewer@0.6.0, docx-vanilla-viewer@0.6.0_

### Features

- **docx:** Add native framework building blocks ([77db7c6](https://github.com/ChristopherVR/ooxml/commit/77db7c6a9965a6851fd0ee42488228a7931a632e))
- **docx:** Expose composable editor building blocks ([79bf480](https://github.com/ChristopherVR/ooxml/commit/79bf4801d8efb256a3e3e6fa81cca2613e6fd0fd))
- **docx:** Inherit shared office themes across editor blocks ([3adb658](https://github.com/ChristopherVR/ooxml/commit/3adb658f212e93a49beec631a618c8802b0c183a))

### Bug Fixes

- **deps:** Align private bindings with their react test host ([f4152ef](https://github.com/ChristopherVR/ooxml/commit/f4152ef04ccdc3e5c9d21ecf59f485b56de2ec52))
- **ui:** Harden composition lifecycle and consumer checks ([6aa52be](https://github.com/ChristopherVR/ooxml/commit/6aa52be88175ca4f46f6f3b1c223ef06a8f1f915))
- **ui:** Preserve live formula drafts and runtime compatibility ([3a7d4f1](https://github.com/ChristopherVR/ooxml/commit/3a7d4f184658c4d69b04bbd36bab7afa3896dd9e))
- **docx:** Preserve angular canvas ownership and events ([9a324bf](https://github.com/ChristopherVR/ooxml/commit/9a324bfcb1d12c832937302715d4c7bd3f757b4e))

### Styling

- Fix the oxfmt and oxlint warnings in the viewers ([db0314f](https://github.com/ChristopherVR/ooxml/commit/db0314f319e3d0508960872260792215477d9ca5))

### Dependencies

- **deps:** Declare native adapter development dependencies ([b5f9957](https://github.com/ChristopherVR/ooxml/commit/b5f9957a65d934ebb4d40ed02bb872dcd24575fb))

## 2026-10-20

_Releases: docx-viewer-mcp@0.1.11_

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 22 updates ([02d7713](https://github.com/ChristopherVR/ooxml/commit/02d7713ceb301921fd6c7706138d64f4c10a9d38))
- **deps:** Merge dependency update ([#94](https://github.com/ChristopherVR/ooxml/issues/94)) ([e381aba](https://github.com/ChristopherVR/ooxml/commit/e381abaa11794233cdea85a9dc6d098d4cb338c4))

## 2026-10-15

_Releases: docx-viewer-mcp@0.1.10_

### Bug Fixes

- **automation:** Add --root and untrusted-content notes to MCP servers ([0da2c7d](https://github.com/ChristopherVR/ooxml/commit/0da2c7d1ec6655f649a608ded1f36dea41f34962))

## 2026-10-10

_Releases: docx-viewer-mcp@0.1.9, docx-react-viewer@0.5.0, docx-vue-viewer@0.5.0, docx-angular-viewer@0.5.0, docx-svelte-viewer@0.5.0, docx-solid-viewer@0.5.0, docx-vanilla-viewer@0.5.0_

### Features

- **docx:** Make ribbon add-in tabs a prop and event of every binding ([819c1a3](https://github.com/ChristopherVR/ooxml/commit/819c1a38c2beb9605676d29994b71a7a6f7e4a15))

### Styling

- Apply oxfmt to files drifted from the formatter ([daeabf2](https://github.com/ChristopherVR/ooxml/commit/daeabf26125af866f90359ac8a5716234d5b8b36))

## 2026-10-09

_Releases: docx-viewer-mcp@0.1.8_

### Dependencies

- **deps:** Bump the production-minor-and-patch group with 5 updates ([#42](https://github.com/ChristopherVR/ooxml/issues/42)) ([fda493e](https://github.com/ChristopherVR/ooxml/commit/fda493e2697908c477ce845019d9c2fe8b591ab2))

## 2026-10-08

_Releases: docx-viewer-mcp@0.1.7, docx-viewer-mcp@0.1.6, docx-core@0.1.13, docx-core@0.1.12, docx-react-viewer@0.4.10, docx-react-viewer@0.4.9, docx-vue-viewer@0.4.10, docx-vue-viewer@0.4.9, docx-angular-viewer@0.4.10, docx-angular-viewer@0.4.9, docx-svelte-viewer@0.4.10, docx-svelte-viewer@0.4.9, docx-solid-viewer@0.4.10, docx-solid-viewer@0.4.9, docx-vanilla-viewer@0.4.10, docx-vanilla-viewer@0.4.9_

### Bug Fixes

- **ci:** Recover unpublished releases and validate manifests ([ae190df](https://github.com/ChristopherVR/ooxml/commit/ae190df2352283303858719fe1db5e58b86903fb))

### Documentation

- Refresh the readmes with webp images and the office suite ([6a800d0](https://github.com/ChristopherVR/ooxml/commit/6a800d062bc911d6c4ea682bdbffa7fc437d1556))

## 2026-10-07

_Releases: docx-viewer-mcp@0.1.5, docx-core@0.1.11, docx-core@0.1.10, docx-core@0.1.9, docx-react-viewer@0.4.8, docx-react-viewer@0.4.7, docx-react-viewer@0.4.6, docx-vue-viewer@0.4.8, docx-vue-viewer@0.4.7, docx-vue-viewer@0.4.6, docx-angular-viewer@0.4.8, docx-angular-viewer@0.4.7, docx-angular-viewer@0.4.6, docx-svelte-viewer@0.4.8, docx-svelte-viewer@0.4.7, docx-svelte-viewer@0.4.6, docx-solid-viewer@0.4.8, docx-solid-viewer@0.4.7, docx-solid-viewer@0.4.6, docx-vanilla-viewer@0.4.8, docx-vanilla-viewer@0.4.7, docx-vanilla-viewer@0.4.6_

### Refactor

- Move the library into src/core, next to src/ui ([3933a88](https://github.com/ChristopherVR/ooxml/commit/3933a88e36784ce5f4bfab0af1ca12eb65d3cd0c))

### Chores

- Merge the release commit into the restructure ([efdb30a](https://github.com/ChristopherVR/ooxml/commit/efdb30a34873f71211e11a39f315b5dc3c3cd82c))

## 2026-10-06

_Releases: docx-core@0.1.8, docx-react-viewer@0.4.5, docx-vue-viewer@0.4.5, docx-angular-viewer@0.4.5, docx-svelte-viewer@0.4.5, docx-solid-viewer@0.4.5, docx-vanilla-viewer@0.4.5_

### Refactor

- Move the library into src/core, next to src/ui ([3933a88](https://github.com/ChristopherVR/ooxml/commit/3933a88e36784ce5f4bfab0af1ca12eb65d3cd0c))
- **e2e:** Move the viewer browser tests to e2e/<product> ([2e4106d](https://github.com/ChristopherVR/ooxml/commit/2e4106d2f240f3440782faf93e711e9eaef06f50))

### Chores

- Merge the release commit into the restructure ([efdb30a](https://github.com/ChristopherVR/ooxml/commit/efdb30a34873f71211e11a39f315b5dc3c3cd82c))

## 2026-10-05

_Releases: docx-core@0.1.6, docx-react-viewer@0.4.3, docx-vue-viewer@0.4.3, docx-angular-viewer@0.4.3, docx-svelte-viewer@0.4.3, docx-solid-viewer@0.4.3, docx-vanilla-viewer@0.4.3_

### Features

- **demos:** Join a shared session by name from any framework demo (by @ChristopherVR) ([bcbb2bc](https://github.com/ChristopherVR/docx-viewer/commit/bcbb2bcb84312559e0172a871df2b755932c80e9))

### Refactor

- **web-component:** Draw the ribbon tab row, collapse and overflow with shared elements (by @ChristopherVR) ([cc57cd9](https://github.com/ChristopherVR/docx-viewer/commit/cc57cd97e602d6f7614d0b1308db895f390ce4c7))
- **web-component:** Use the shared KeyTip assignment and badges (by @ChristopherVR) ([c540a20](https://github.com/ChristopherVR/docx-viewer/commit/c540a20fba0a7a68996eaacd8ee9013bfe1e0456))
- **web-component:** Import the document statistics from ooxml-core (by @ChristopherVR) ([172e87d](https://github.com/ChristopherVR/docx-viewer/commit/172e87df2ac0bb633e5c1c77f674c9da82f3d455))
- **web-component:** Import column, line spacing and section helpers from ooxml-core (by @ChristopherVR) ([77f820f](https://github.com/ChristopherVR/docx-viewer/commit/77f820f3e802ed4f3711c5b9a956265969eb4f5d))
- **web-component:** Take the editor from ooxml-ui/docx and update the toolchain (by @ChristopherVR) ([3cd4d87](https://github.com/ChristopherVR/docx-viewer/commit/3cd4d876838421743fca9d7fa0666d775d597207))

### Documentation

- **site:** Add getting started, api, theming and demos pages (by @ChristopherVR) ([0152d87](https://github.com/ChristopherVR/docx-viewer/commit/0152d871e4249595c9fd9b51334683baf43cf84f))
- Point the editor entries at ooxml-ui/docx (by @ChristopherVR) ([edbaaff](https://github.com/ChristopherVR/docx-viewer/commit/edbaaff118dfbe857c8ba09110d6979fff24e0ce))

### Build & CI

- **deps:** Adopt ooxml-ui 0.26.0 (by @ChristopherVR) ([5a3bde4](https://github.com/ChristopherVR/docx-viewer/commit/5a3bde4e165a9dd71c95416328df79675e220122))
- **deps:** Adopt ooxml-ui 0.27.0 (by @ChristopherVR) ([7db5d6e](https://github.com/ChristopherVR/docx-viewer/commit/7db5d6ea9e836d05a4a089055855f92c7a48c5f9))
- **deps:** Adopt ooxml-core 0.18.0 and ooxml-ui 0.27.1 (by @ChristopherVR) ([a020eb9](https://github.com/ChristopherVR/docx-viewer/commit/a020eb9bd5a7b8fdeebb816d3ec3c78c9c56a3da))
- **deps:** Adopt ooxml-core 0.19.0 and ooxml-ui 0.27.1 (by @ChristopherVR) ([3049491](https://github.com/ChristopherVR/docx-viewer/commit/3049491c83cfd55036cd794c31f4a1ba57219515))
- **deps:** Adopt ooxml-ui 0.27.2 (by @github-actions[bot]) ([14b579f](https://github.com/ChristopherVR/docx-viewer/commit/14b579fd9737e7d0f43a9e61beb43150de7d2186))

## 2026-10-05

_Releases: docx-viewer-mcp@0.1.3, docx-core@0.1.5, docx-react-viewer@0.4.2, docx-vue-viewer@0.4.2, docx-angular-viewer@0.4.2, docx-svelte-viewer@0.4.2, docx-solid-viewer@0.4.2, docx-vanilla-viewer@0.4.2_

### Refactor

- **web-component:** Use the shared office-ui-context-menu (by @ChristopherVR) ([4a5a4a3](https://github.com/ChristopherVR/docx-viewer/commit/4a5a4a37e50f51a5cd3b9e595323d78421a274b8))
- **web-component:** Draw the status bar with shared ooxml-ui elements (by @ChristopherVR) ([70871a8](https://github.com/ChristopherVR/docx-viewer/commit/70871a84308d14df45b0787cc88a6a35ab2158a4))
- **web-component:** Build the format dialogs on the shared office-ui-dialog (by @ChristopherVR) ([a273ad8](https://github.com/ChristopherVR/docx-viewer/commit/a273ad8d97a800b73594bd204b8545dc5b069a1b))
- **web-component:** Build the File view on the shared office-ui-backstage (by @ChristopherVR) ([93ee934](https://github.com/ChristopherVR/docx-viewer/commit/93ee9341f451d3d593b241b39acc38c982a325f7))
- **web-component:** Draw the title bar and shortcut help with shared elements (by @ChristopherVR) ([a45dd66](https://github.com/ChristopherVR/docx-viewer/commit/a45dd66883f3fd7cbe1d89fad1eb8326f601d786))

### Documentation

- Record that Update Table honours outline levels and style mappings (by @ChristopherVR) ([a72f8e2](https://github.com/ChristopherVR/docx-viewer/commit/a72f8e27f9c7dfce6d4a0ed3239f81a0bedce951))

### Build & CI

- **deps:** Adopt ooxml-core 0.15.0 and ooxml-ui 0.21.0 (by @ChristopherVR) ([91eac57](https://github.com/ChristopherVR/docx-viewer/commit/91eac573a278cc9a2f23e4a85871ddc6eb33d9c6))
- Follow ooxml-core and ooxml-ui releases automatically (by @ChristopherVR) ([d3d3209](https://github.com/ChristopherVR/docx-viewer/commit/d3d3209f24ec66c615f3091e0f07f8993a0fac79))
- **deps:** Update all dependencies to latest (by @ChristopherVR) ([b0fd02d](https://github.com/ChristopherVR/docx-viewer/commit/b0fd02decdbcdca871d4ac8b21967c6a24d4cbbf))

## 2026-10-03

_Releases: docx-viewer-mcp@0.1.2, docx-core@0.1.4, docx-react-viewer@0.4.1, docx-vue-viewer@0.4.1, docx-angular-viewer@0.4.1, docx-svelte-viewer@0.4.1, docx-solid-viewer@0.4.1, docx-vanilla-viewer@0.4.1_

### Documentation

- **packages:** Align npm readmes with powerpoint structure (by @ChristopherVR) ([e6c664c](https://github.com/ChristopherVR/docx-viewer/commit/e6c664ccc06d5e207e4fd7c5a455433ab8868976))

### Chores

- **repo:** Remove Codex co-author trailers (by @ChristopherVR) ([cfa6b9f](https://github.com/ChristopherVR/docx-viewer/commit/cfa6b9f7268bdc39593bdb87a9818a7c3d1c3da5))

## 2026-10-03

_Releases: docx-viewer-mcp@0.1.1_

### Features

- **release:** Add core backed Word MCP tools (by @ChristopherVR) ([ebae8c7](https://github.com/ChristopherVR/docx-viewer/commit/ebae8c7a59641b3b3a59dc41c193d77e303d0bb4))

### Bug Fixes

- **release:** Stage planned package versions and changelogs (by @ChristopherVR) ([652c149](https://github.com/ChristopherVR/docx-viewer/commit/652c1498f4fd939c81cee0c10b7b9ad5e0525944))

### Documentation

- Remove stale npm publication notices (by @ChristopherVR) ([ed78f9f](https://github.com/ChristopherVR/docx-viewer/commit/ed78f9fce9198cd92ce51c79b9d36e7f6a33f37c))

## 2026-10-03

_Releases: docx-core@0.1.3, docx-react-viewer@0.4.0, docx-vue-viewer@0.4.0, docx-angular-viewer@0.4.0, docx-svelte-viewer@0.4.0, docx-solid-viewer@0.4.0, docx-vanilla-viewer@0.4.0_

### Features

- **web-component:** Edit selected cell vertical alignment (by @ChristopherVR) ([f744de1](https://github.com/ChristopherVR/docx-viewer/commit/f744de14876ad306fd8791f8ff2e38b987741b0b))

### Bug Fixes

- **web-component:** Preserve formatting in clipboard commands (by @ChristopherVR) ([453a451](https://github.com/ChristopherVR/docx-viewer/commit/453a451c1ce24044a2896feb58704f7eb318fb5f))
- **web-component:** Map print clicks to visible glyph boundaries (by @ChristopherVR) ([fc4e047](https://github.com/ChristopherVR/docx-viewer/commit/fc4e04778bdb4f38d6b8ec54e693c5f4f0b08220))

### Documentation

- Record alignment clipboard and print cursor coverage (by @ChristopherVR) ([7ba78de](https://github.com/ChristopherVR/docx-viewer/commit/7ba78de4f5d450354b55f302302a000e0af7f151))

### Dependencies

- **deps:** Consume shared alignment and layout source ranges (by @ChristopherVR) ([81b8c51](https://github.com/ChristopherVR/docx-viewer/commit/81b8c5148f139f9e8eadde14491eb167b042072b))

## 2026-10-03

_Releases: docx-core@0.1.2, docx-react-viewer@0.3.0, docx-vue-viewer@0.3.0, docx-angular-viewer@0.3.0, docx-svelte-viewer@0.3.0, docx-solid-viewer@0.3.0, docx-vanilla-viewer@0.3.0_

### Features

- **web-component:** Edit margins for selected table cells (by @ChristopherVR) ([52605c4](https://github.com/ChristopherVR/docx-viewer/commit/52605c40112d7c0f3a6c6c585c97dbabdafc7aed))
- **web-component:** Display and preserve imported equations (by @ChristopherVR) ([3286dc2](https://github.com/ChristopherVR/docx-viewer/commit/3286dc25f8258e17988a7a718b79c2c9466507f3))

### Bug Fixes

- **web-component:** Wrap scaled words across formatting runs (by @ChristopherVR) ([7821875](https://github.com/ChristopherVR/docx-viewer/commit/7821875536909eda84493337f23c8e0d861cc2ba))

### Documentation

- Record equation and cell margin support boundaries (by @ChristopherVR) ([a96105e](https://github.com/ChristopherVR/docx-viewer/commit/a96105ebb9edd360d24e0c6f9be92846a630e455))

### Dependencies

- **deps:** Consume shared equation and cell margin support (by @ChristopherVR) ([9e943fa](https://github.com/ChristopherVR/docx-viewer/commit/9e943fa61bb2f380c2a2cd1153bb1f0f6e276819))

## 2026-10-03

_Releases: docx-core@0.1.1, docx-react-viewer@0.2.0, docx-vue-viewer@0.2.0, docx-angular-viewer@0.2.0, docx-svelte-viewer@0.2.0, docx-solid-viewer@0.2.0, docx-vanilla-viewer@0.2.0_

### Features

- **web-component:** Improve file home and live editor options (by @ChristopherVR) ([7db1f08](https://github.com/ChristopherVR/docx-viewer/commit/7db1f08933994c46e98dab9b2464d2249391ac7b))
- **web-component:** Edit table shading with undo and preservation (by @ChristopherVR) ([1525735](https://github.com/ChristopherVR/docx-viewer/commit/15257358ed6653bb87047d501eec6558fb9b6b8e))

### Bug Fixes

- **build:** Ignore retired workspace artifacts in shared checks (by @ChristopherVR) ([6a7d531](https://github.com/ChristopherVR/docx-viewer/commit/6a7d531635ae91f74d155bf442347c5384e61b1c))

### Documentation

- Make AGENTS.md canonical and import it from CLAUDE.md (by @ChristopherVR) ([29e25e9](https://github.com/ChristopherVR/docx-viewer/commit/29e25e9a32791f30ad151299389365d70af0780b))
- Refresh word parity milestones and current evidence (by @ChristopherVR) ([ec8dca6](https://github.com/ChristopherVR/docx-viewer/commit/ec8dca6ae22b524c78646b9f6d0e53b3159bd352))

### Build & CI

- **release:** Run the release workflow hourly (by @ChristopherVR) ([960330a](https://github.com/ChristopherVR/docx-viewer/commit/960330a22ffce807c4005c6b09813afaa9f7ccd1))

### Dependencies

- **deps:** Consume the published office core table fixes (by @ChristopherVR) ([a7c1616](https://github.com/ChristopherVR/docx-viewer/commit/a7c16165fb91b88b4688a69fca13c4eecef3659e))
- **deps:** Align shared controls with the current office core (by @ChristopherVR) ([5f379cd](https://github.com/ChristopherVR/docx-viewer/commit/5f379cd71b4ad47fa8bb217ce6067af2c82da89a))

## 2026-10-02

_Releases: docx-react-viewer@0.1.0, docx-vue-viewer@0.1.0, docx-angular-viewer@0.1.0, docx-svelte-viewer@0.1.0, docx-solid-viewer@0.1.0, docx-vanilla-viewer@0.1.0_

### Features

- Add shared Word editor and multi-framework demos (by @ChristopherVR) ([77ea606](https://github.com/ChristopherVR/docx-viewer/commit/77ea606625752f976ed426967614b3bf31e13403))
- **editor:** Add Word run formatting and safe table editing (by @ChristopherVR) ([c06bbaf](https://github.com/ChristopherVR/docx-viewer/commit/c06bbaf25d6b5baa3e57dbcd2ee1bc88e0be1b16))
- **editor:** Add line spacing and hard line breaks (by @ChristopherVR) ([b414ec4](https://github.com/ChristopherVR/docx-viewer/commit/b414ec46857e1309ff31aa7603bf033874301c84))
- **editor:** Add collaboration, multilingual editing and search (by @ChristopherVR) ([da68728](https://github.com/ChristopherVR/docx-viewer/commit/da687283507df6e7aa6886fe866405c454aaa16c))
- Add list numbering, sections, breaks, headers/footers and notes (by @ChristopherVR) ([6a5462f](https://github.com/ChristopherVR/docx-viewer/commit/6a5462f973d64dfa3268baba4fb0c73f3fa76d5a))
- **layout:** Add pagination engine and Print Layout view (by @ChristopherVR) ([c30c6e1](https://github.com/ChristopherVR/docx-viewer/commit/c30c6e1d456e2357239468e1946d4577e544fb9c))
- **review:** Add tracked changes and comments (by @ChristopherVR) ([4d7a1e5](https://github.com/ChristopherVR/docx-viewer/commit/4d7a1e52e0417ccff8319355dd244da30af2b40e))
- **core:** Add theme, character styles and table fidelity (by @ChristopherVR) ([8bf918c](https://github.com/ChristopherVR/docx-viewer/commit/8bf918cbd8f2115f668d0446acbe146253249eeb))
- Add inline pictures, hyperlinks and bookmarks (by @ChristopherVR) ([7e0ff2b](https://github.com/ChristopherVR/docx-viewer/commit/7e0ff2bf6c6428057d4ef8eaa0bf2ccb6c4e68f5))
- **editor:** Add Word-style window chrome and full-screen demo (by @ChristopherVR) ([7a5744c](https://github.com/ChristopherVR/docx-viewer/commit/7a5744c156bec56803dcd85adb53825641c9bbaf))
- **editor:** Add picture, hyperlink, character style and hidden-text commands (by @ChristopherVR) ([535758a](https://github.com/ChristopherVR/docx-viewer/commit/535758a75d88e2c886117f17d73a55e01fd6fed6))
- **editor:** Resize pictures, edit alt text, and honor toggle cancellation (by @ChristopherVR) ([5a3aa2d](https://github.com/ChristopherVR/docx-viewer/commit/5a3aa2d8eaad0569ced99a89aaad656913556675))
- **layout:** Show headers, footers and page numbers in Print Layout (by @ChristopherVR) ([825fbf5](https://github.com/ChristopherVR/docx-viewer/commit/825fbf5de71598bbdc4a2c60888805d9f8256ba7))
- Edit headers and footers in place (by @ChristopherVR) ([9699a8b](https://github.com/ChristopherVR/docx-viewer/commit/9699a8b50c4d962dc30af079d087c323f55c0862))
- Edit footnotes and endnotes in place (by @ChristopherVR) ([4976310](https://github.com/ChristopherVR/docx-viewer/commit/497631029e768d1f58761f26a6fdfc8b0e139884))
- Insert footnotes and endnotes (by @ChristopherVR) ([7ae74f4](https://github.com/ChristopherVR/docx-viewer/commit/7ae74f45712b6ab8ff962cd9bb088a38acac0ad5))
- Edit sections, page setup and section breaks (by @ChristopherVR) ([235d2f1](https://github.com/ChristopherVR/docx-viewer/commit/235d2f1740e19b283bcd807173c84cac881f0c60))
- **tables:** Render table style text formatting and cell margins (by @ChristopherVR) ([3cdfe41](https://github.com/ChristopherVR/docx-viewer/commit/3cdfe414077d94554f104882fb0887b58d2a6c15))
- **sections:** Edit different first page and page numbering (by @ChristopherVR) ([a6d12da](https://github.com/ChristopherVR/docx-viewer/commit/a6d12da51c6880eb8d5ee6dfb8df9da3493bf390))
- Pictures and links in headers, footers and notes (by @ChristopherVR) ([e4522f5](https://github.com/ChristopherVR/docx-viewer/commit/e4522f5e1de53afa78a71e418bec90edfc93aa94))
- **pictures:** Approximate floating picture wrapping (by @ChristopherVR) ([f904915](https://github.com/ChristopherVR/docx-viewer/commit/f9049151102532f15621e1435d429627fe9d6d64))
- **editor:** Ribbon targets the header, footer or note being edited (by @ChristopherVR) ([cd9d309](https://github.com/ChristopherVR/docx-viewer/commit/cd9d30953f667e414e62f833a72f2d1927b51bad))
- **sections:** Vertical alignment, odd/even breaks and odd/even headers (by @ChristopherVR) ([309b113](https://github.com/ChristopherVR/docx-viewer/commit/309b11359f14e3aa497b0a1ed8b600db35357a0f))
- **fields:** Update DATE and TIME fields in Print Layout (by @ChristopherVR) ([6890466](https://github.com/ChristopherVR/docx-viewer/commit/6890466525f91ae404b3ae998d69b82ff8228eb6))
- **pictures:** SVG pictures with PNG fallback (by @ChristopherVR) ([e583d8a](https://github.com/ChristopherVR/docx-viewer/commit/e583d8a4835571fb5d6d2ed8fb2a6525f61ecfda))
- **fields:** Editable complex and simple fields (by @ChristopherVR) ([43a7f7d](https://github.com/ChristopherVR/docx-viewer/commit/43a7f7d4da59210c7ecd80551402eb5f8a9b506a))
- **toc:** Insert and update tables of contents; paragraph tab stops (by @ChristopherVR) ([ce93a8d](https://github.com/ChristopherVR/docx-viewer/commit/ce93a8d529794878394d9b85aef10a16d5a75769))
- **print-layout:** Paginate inline pictures and position floating pictures (by @ChristopherVR) ([d68e089](https://github.com/ChristopherVR/docx-viewer/commit/d68e08945823b0c65badb45c855c2c7eccec3c25))
- **print-layout:** Style-resolved run metrics and metric-compatible fonts (by @ChristopherVR) ([f3f37fb](https://github.com/ChristopherVR/docx-viewer/commit/f3f37fb314cd5885c446aa4fcbf0cc7626e89d18))
- **comments:** Comment ranges spanning paragraphs; decimal comment ids (by @ChristopherVR) ([166e482](https://github.com/ChristopherVR/docx-viewer/commit/166e4825710cee33048ad581492c8632c0c8f661))
- **revisions:** Link tracked moves and keep their range markers (by @ChristopherVR) ([2ab59b2](https://github.com/ChristopherVR/docx-viewer/commit/2ab59b2f42f6eb877c34d3625b5448b4ae67548a))
- **print-layout:** Indents, tab stops with leaders, and list labels (by @ChristopherVR) ([a4f55a6](https://github.com/ChristopherVR/docx-viewer/commit/a4f55a6c29354ff452debae4af05fc37c8ad4140))
- **print-layout:** Header and footer pictures (by @ChristopherVR) ([b993c0d](https://github.com/ChristopherVR/docx-viewer/commit/b993c0dd088a4d114f8649eba3e8ffc5cd1374b1))
- **toc:** Hyperlinked entries with _Toc bookmarks and PAGEREF fields (by @ChristopherVR) ([5254ad9](https://github.com/ChristopherVR/docx-viewer/commit/5254ad96f008b9f7e78972052c680e0f45c94e3d))
- **editor:** Tab stops and leaders on the editing surface (by @ChristopherVR) ([f8181a8](https://github.com/ChristopherVR/docx-viewer/commit/f8181a887aba2a8e78b67706f06966cb2d67bee2))
- **track-changes:** Record moves; keep pasted formatting valid (by @ChristopherVR) ([5196ee7](https://github.com/ChristopherVR/docx-viewer/commit/5196ee7b9107d741251b11a1893115cba5939139))
- Word defaults for new documents; Print Layout tables (by @ChristopherVR) ([614d0fd](https://github.com/ChristopherVR/docx-viewer/commit/614d0fde2b600e601317c9aa1c226bda1e86b5f1))
- **print-layout:** Footnotes, endnotes and superscripts (by @ChristopherVR) ([2c48fc5](https://github.com/ChristopherVR/docx-viewer/commit/2c48fc5c2e8411f63c18cd06287426ab02bab363))
- **print-layout:** Baseline-aligned text (by @ChristopherVR) ([4ad14db](https://github.com/ChristopherVR/docx-viewer/commit/4ad14db7534cbc6935460f35b90e3140a19a54f7))
- **tables:** Row heights, header rows, keep-together and default cell margins (by @ChristopherVR) ([788b74a](https://github.com/ChristopherVR/docx-viewer/commit/788b74a6358f2081844f056fa91813569078c06f))
- **pagination:** Keep-with-next, keep-lines, widow control, contextual spacing (by @ChristopherVR) ([55ece2b](https://github.com/ChristopherVR/docx-viewer/commit/55ece2b0b6823983ea00fc44767e249c680e648f))
- Paragraph borders and shading (by @ChristopherVR) ([d9af53f](https://github.com/ChristopherVR/docx-viewer/commit/d9af53f85c6e9592f5df4cf285a6e1f65e845942))
- Added schemas (by @ChristopherVR) ([13ee39c](https://github.com/ChristopherVR/docx-viewer/commit/13ee39cc509504dbcc53f2b37b1e710432e4f526))
- **web-component:** Design tokens, dark mode and focus ring (by @claude) ([65d4d97](https://github.com/ChristopherVR/docx-viewer/commit/65d4d97d9dac947cf9a1d84c80f53f5d7e993e47))
- **core:** Schema-typed parsing with generated ECMA-376 simple types (by @claude) ([5aeb7b5](https://github.com/ChristopherVR/docx-viewer/commit/5aeb7b552eab29c6f3cdd8f88756d3a6a752065e))
- **web-component:** Typed events, reflected attributes and shared binding keys (by @claude) ([8b3d7a2](https://github.com/ChristopherVR/docx-viewer/commit/8b3d7a2c72e23a458ff12ef42a3cb9ba8da7b05d))
- **core:** Validate the model before save; write table cell props, exact jc and unique docPr ids (by @claude) ([fa24aac](https://github.com/ChristopherVR/docx-viewer/commit/fa24aacd9341604fa357c78a0a0d7ef34e4c134c))
- **web-component:** Page thumbnail rail, save/dirty API and ribbon customisation (by @claude) ([0239e27](https://github.com/ChristopherVR/docx-viewer/commit/0239e275630bdf4129de81febf143fcaf037846a))
- **web-component:** Central keyboard shortcuts, shortcut help and context menu (by @claude) ([581369f](https://github.com/ChristopherVR/docx-viewer/commit/581369feb861e700f81eec62f9a43d44dfc7afa0))
- **web-component:** Stable kebab-case ribbon action ids for hiddenActions (by @claude) ([a6441cb](https://github.com/ChristopherVR/docx-viewer/commit/a6441cb8d97e250bb3dc7c38c20879881841ed11))
- **web-component:** Per-locale strings with de, es and zh-CN, no hard-coded UI English (by @claude) ([7c609c1](https://github.com/ChristopherVR/docx-viewer/commit/7c609c1b1e9dab547a0f19af761915ce33a0c7a1))
- **core:** Create header/footer parts on save and write paragraph shading and borders (by @ChristopherVR) ([ec49241](https://github.com/ChristopherVR/docx-viewer/commit/ec492419dc52e83bbfda5866dac8f964111a153b))
- **web-component:** Word-style ribbon across every tab, dialogs and real commands (by @ChristopherVR) ([94a776b](https://github.com/ChristopherVR/docx-viewer/commit/94a776bc2d2aa4d4c40b7fcb2688b5fdefd2dc27))
- **web-component:** Word-style File backstage with Info, Save As, Print, Export and Options (by @ChristopherVR) ([1f7c3c0](https://github.com/ChristopherVR/docx-viewer/commit/1f7c3c027c9efff0c4d6cb55164d936cd11332f1))
- **web-component:** Word-style Styles gallery and Editing group on Home (by @ChristopherVR) ([df9232e](https://github.com/ChristopherVR/docx-viewer/commit/df9232e012aea84701f63d12c8d9440c1dd6fc9c))
- **web-component:** Home > Sort for selected paragraphs (by @ChristopherVR) ([9498d92](https://github.com/ChristopherVR/docx-viewer/commit/9498d929bcaae303adf6e6b5eea97df2c584bff6))
- **web-component:** Insert tab gets a table size picker, Bookmark dialog, Cover Page and Horizontal Line (by @ChristopherVR) ([a5009d7](https://github.com/ChristopherVR/docx-viewer/commit/a5009d753d0a75c5978ec00dc96d5e25fa4e1387))
- **web-component:** Page Setup dialog on Layout and outstanding-work update (by @ChristopherVR) ([cf7b815](https://github.com/ChristopherVR/docx-viewer/commit/cf7b8153510d728b0c36f037f84d2d52009ab678))
- **web-component:** View > Ruler with margins, inch ticks and indent markers (by @ChristopherVR) ([ee075dc](https://github.com/ChristopherVR/docx-viewer/commit/ee075dc997a90e490e73ce97ff58d9414ba853ed))
- **web-component:** References tab gets TOC depth and removal, captions and cross-references (by @ChristopherVR) ([49dcb35](https://github.com/ChristopherVR/docx-viewer/commit/49dcb357f772beb0671118ed2dd892ee7cae1f52))
- **web-component:** Review comments group gains Delete, Previous and Next (by @ChristopherVR) ([9921a8e](https://github.com/ChristopherVR/docx-viewer/commit/9921a8e732cdf017ca9fd89774624990ad84bdd4))
- **core:** Model page background and hyphenation settings (by @ChristopherVR) ([65e12fc](https://github.com/ChristopherVR/docx-viewer/commit/65e12fcba549494bff6c8d21782e96b9ccf26fb2))
- **web-component:** Ribbon parity pass with galleries, colour pickers, KeyTips, overflow and Zoom dialog (by @ChristopherVR) ([6555c45](https://github.com/ChristopherVR/docx-viewer/commit/6555c450267346b295995eea353b611e7c57217f))
- **web-component:** Margins gallery gains Custom Margins (by @ChristopherVR) ([904fd50](https://github.com/ChristopherVR/docx-viewer/commit/904fd50793d90c3397c4f84963a8b86f0620193e))
- **web-component:** Drag Ruler indent markers (by @ChristopherVR) ([1d6faac](https://github.com/ChristopherVR/docx-viewer/commit/1d6faacd6225604a9b4ec224c04eeae2f650a292))
- Insert > Drop Cap with framePr round trip and layout folding (by @ChristopherVR) ([cabd832](https://github.com/ChristopherVR/docx-viewer/commit/cabd8327d111f8d86a0a0294fb476b5e8510352d))
- Read text boxes and show their text read-only (by @ChristopherVR) ([f9e3c56](https://github.com/ChristopherVR/docx-viewer/commit/f9e3c565134048bb5b9082a3b8ef286534cb8d74))
- Home > Multilevel List with legal and outline styles (by @ChristopherVR) ([c113f64](https://github.com/ChristopherVR/docx-viewer/commit/c113f64cfdad3df8ae1e6bd1e7259680d3bd63f7))
- **web-component:** Borders and Shading dialog (by @ChristopherVR) ([ea1d591](https://github.com/ChristopherVR/docx-viewer/commit/ea1d591038fa646df4987d2f81000859e88819a3))
- Layout > Line Numbers with Print Layout rendering (by @ChristopherVR) ([881da88](https://github.com/ChristopherVR/docx-viewer/commit/881da88edbfb0d5592ef4d31819164c54a2cff22))
- **web-component:** References > Update Fields for SEQ, REF and PAGEREF (by @ChristopherVR) ([ff8c082](https://github.com/ChristopherVR/docx-viewer/commit/ff8c082167f909749d28a371721ae89847fb221a))
- Marker font controls for Define New Multilevel List (by @ChristopherVR) ([ef462cf](https://github.com/ChristopherVR/docx-viewer/commit/ef462cfe43fc24f62a1f65a0313967127a8ac23f))
- Heading-linked styles in Define New Multilevel List (by @ChristopherVR) ([c89e0e0](https://github.com/ChristopherVR/docx-viewer/commit/c89e0e001222c53b2134b8be7f8b3d2e07ca5c36))
- **web-component:** Heading-linked outlines in the Multilevel List gallery (by @ChristopherVR) ([40258a3](https://github.com/ChristopherVR/docx-viewer/commit/40258a3ace72df7c0e040fd7fd55b34222a8a2be))
- Editable document properties (title, subject, author, tags, comments) (by @ChristopherVR) ([3f53c23](https://github.com/ChristopherVR/docx-viewer/commit/3f53c233dd20c7c961a4137779ee3098e203aa84))
- Explicit tab stop per level in Define New Multilevel List (by @ChristopherVR) ([e7667ad](https://github.com/ChristopherVR/docx-viewer/commit/e7667ad28995dafc80e4a18f855f4058b663d81b))
- References > Table of Figures with update, and fix escaped field tests (by @ChristopherVR) ([4b239e2](https://github.com/ChristopherVR/docx-viewer/commit/4b239e2e2bf0759ba84cb27956969f7a80d53d9f))
- **web-component:** Update Fields also rebuilds the TOC and tables of figures (by @ChristopherVR) ([c56b3ae](https://github.com/ChristopherVR/docx-viewer/commit/c56b3ae06e1d42f2440b715aa1d5b182eda8516e))
- Table and cell border editor (Home > Borders and Borders and Shading Apply to) (by @ChristopherVR) ([2597e65](https://github.com/ChristopherVR/docx-viewer/commit/2597e65dc1bb083222922d89c68492c345264955))
- Layout > Page Borders (model, pgBorders write, Print Layout drawing, dialog) (by @ChristopherVR) ([99c4159](https://github.com/ChristopherVR/docx-viewer/commit/99c41590fac6aa108a518f7682d56428b8dd6824))
- Insert > Text Box (inline, editable), plus text-box line display and image run merge fixes (by @ChristopherVR) ([4d76849](https://github.com/ChristopherVR/docx-viewer/commit/4d768492d4ec50661356d63ff1431d0397cf77dc))
- Layout > Watermark (text watermark VML in headers, Print Layout layer, dialog) (by @ChristopherVR) ([21ec767](https://github.com/ChristopherVR/docx-viewer/commit/21ec7671afec67ba76f8da9b56d5059594591269))
- **web-component:** Inserting a caption also refreshes REF results that quote captions (by @ChristopherVR) ([c86273a](https://github.com/ChristopherVR/docx-viewer/commit/c86273a6959a63e2a08ad9bde21146fea858b500))
- **bindings:** Re-export the document model from every editor package (by @ChristopherVR) ([abf4e79](https://github.com/ChristopherVR/docx-viewer/commit/abf4e796049ab6584047c0cb66ba6c0af5396259))
- **web-component:** Display SmartArt from its cached drawing (by @ChristopherVR) ([4d5424c](https://github.com/ChristopherVR/docx-viewer/commit/4d5424cda33dccf12f009d33d2115fbbc74729b6))

### Bug Fixes

- **tables:** Keep cell formatting on edit, render table styles, write valid new tables (by @ChristopherVR) ([bf63864](https://github.com/ChristopherVR/docx-viewer/commit/bf63864b2f04487832e2ab366a9fd9385cba81dd))
- **notes:** Show note references in the document's number format (by @ChristopherVR) ([857fde5](https://github.com/ChristopherVR/docx-viewer/commit/857fde5c5908c01fa886420b33b3dc2faa6212fa))
- **revisions:** Save editor revision ids as decimals (by @ChristopherVR) ([bebb185](https://github.com/ChristopherVR/docx-viewer/commit/bebb1859f05b11a7528e9065cd061645a7dc058e))
- **formatting:** Word toggle-property semantics and explicit offs (by @ChristopherVR) ([84ad25d](https://github.com/ChristopherVR/docx-viewer/commit/84ad25d34f2e86460451bbaf05c0e9c2d9b1dcae))
- **core:** Write schema-ordered numbering, sectPr and drawing extents; make schema test real (by @claude) ([2b95fb7](https://github.com/ChristopherVR/docx-viewer/commit/2b95fb7ec32a2eae925d29f06d1302dfd059e785))
- **web-component:** Fit ribbon labels per locale, split tab keys, relocalize presence (by @claude) ([0881cfc](https://github.com/ChristopherVR/docx-viewer/commit/0881cfcfaa6d1c7dcd995e74a33fa37f4187dfc0))
- **packaging:** Viewer Svelte component imports bindings helpers; typed svelte.d.ts (by @claude) ([ac57529](https://github.com/ChristopherVR/docx-viewer/commit/ac575296c0d13efb5ac4625c34ffd136b1e6c603))
- **web-component:** Keep Define New Multilevel List within 720px with marker font row (by @ChristopherVR) ([cfee3e7](https://github.com/ChristopherVR/docx-viewer/commit/cfee3e78ef6812f44c204a4f5b844cc7f0f066e4))

### Refactor

- **core:** Remove writer helpers superseded by write-inline (by @ChristopherVR) ([f400024](https://github.com/ChristopherVR/docx-viewer/commit/f40002444f3c1dc14f1272e967c03c06865dabaa))
- **editor:** Move parts, page setup and list commands out of the component (by @ChristopherVR) ([bc8da60](https://github.com/ChristopherVR/docx-viewer/commit/bc8da6060474a78300616d83a55ec58c1d07b04a))
- Split ribbon, schema, model, adapter and collaboration modules (by @ChristopherVR) ([a3a1aee](https://github.com/ChristopherVR/docx-viewer/commit/a3a1aee3bf584c448f5de260b24a584dce346a60))
- Split range markers and body editor plugins into modules (by @ChristopherVR) ([7490a17](https://github.com/ChristopherVR/docx-viewer/commit/7490a17239c905b80c290b69402836fb704f50e6))
- **core:** Split oversized model and write modules (by @claude) ([b821cb6](https://github.com/ChristopherVR/docx-viewer/commit/b821cb64068d2b1887576770ea63de1fdcfbbc74))
- **web-component:** Split run mark construction out of run-adapter (by @claude) ([d4a2adf](https://github.com/ChristopherVR/docx-viewer/commit/d4a2adfe007d805912fa96bdf35e59d9dcc59243))
- **core,legacy:** Make source safe under noUncheckedIndexedAccess (by @claude) ([78b75e7](https://github.com/ChristopherVR/docx-viewer/commit/78b75e79a22e6d5e3aa0f3d9ebe068350143d74b))
- **web-component:** Make UI packages safe under noUncheckedIndexedAccess (by @claude) ([ec4a233](https://github.com/ChristopherVR/docx-viewer/commit/ec4a233783fe6066f1e8f814e671fb15638b8d82))
- **core:** Brand model measurements as Twips, SignedTwips and EighthPoints (by @claude) ([b4ee400](https://github.com/ChristopherVR/docx-viewer/commit/b4ee40048cb4d8a5f31ee26c5c23f7ff6cdbee89))
- **core:** Consume @christophervr/ooxml-units from the shared ooxml-core repo (by @ChristopherVR) ([3be6e4c](https://github.com/ChristopherVR/docx-viewer/commit/3be6e4c3a3e249f917fbf452c1ef2b2618f57216))
- **core:** Build the Word XML helpers on @christophervr/ooxml-xml (by @ChristopherVR) ([8795a34](https://github.com/ChristopherVR/docx-viewer/commit/8795a344f0656bcd810403927bf4a2c0518fac52))
- **core:** Consume relationship and content-type handling from ooxml-opc (by @ChristopherVR) ([5fbdea1](https://github.com/ChristopherVR/docx-viewer/commit/5fbdea1af1766ffba4b3580f50b735956591dc1f))
- Consume the single @christophervr/ooxml-core package (by @ChristopherVR) ([9fdcc2f](https://github.com/ChristopherVR/docx-viewer/commit/9fdcc2fc2a50dc59bf585e3b2138cc83e6047a26))
- **core:** Reduce docx-core to a thin re-export of @christophervr/ooxml-core/docx (by @ChristopherVR) ([76fb536](https://github.com/ChristopherVR/docx-viewer/commit/76fb536f2f9f6f9931226a10ac8b9aeef46c316f))
- **packages:** Publish one self-contained package per framework (by @ChristopherVR) ([f009c62](https://github.com/ChristopherVR/docx-viewer/commit/f009c6266315805753bcc55ce0688272396a8d9b))
- Adopt ooxml-core layout, load and collab areas (by @ChristopherVR) ([aa42730](https://github.com/ChristopherVR/docx-viewer/commit/aa427301f8af62707e50db6c915afa0b91b579a6))

### Documentation

- **schemas:** Add Ecma and W3C licence texts for the vendored XSDs (by @claude) ([210a1a5](https://github.com/ChristopherVR/docx-viewer/commit/210a1a576906172045c844c279c6e6e1ceda23c3))

### Testing

- Make browser runner resilient to missing pinned Chromium; document schema licence provenance (by @claude) ([6299813](https://github.com/ChristopherVR/docx-viewer/commit/6299813b28fa36f2de2078f1ab1c260194434187))
- **core:** Make tests safe under noUncheckedIndexedAccess (by @claude) ([ac9f888](https://github.com/ChristopherVR/docx-viewer/commit/ac9f8887cb56aad68b36d09fb05868d611cdf0c3))

### Build & CI

- Consume the published @christophervr/ooxml-core ^0.1.0 (by @ChristopherVR) ([38df96a](https://github.com/ChristopherVR/docx-viewer/commit/38df96a11de41072ece01648b8da118fe5729b7a))
- Publish under unscoped docx-* package names (by @ChristopherVR) ([44b369f](https://github.com/ChristopherVR/docx-viewer/commit/44b369ff2df6e34f210f7752ebd510df9464b405))
- Depend on the unscoped ooxml-core and ooxml-ui (by @ChristopherVR) ([c5be466](https://github.com/ChristopherVR/docx-viewer/commit/c5be466453eff0b35474b076558ba437f333b13e))

### Styling

- Apply oxfmt across the workspace (by @ChristopherVR) ([e9b3725](https://github.com/ChristopherVR/docx-viewer/commit/e9b3725582062b8140f76f7019912961b81b7ce8))
- **demo:** Widen style pickers and add a favicon (by @ChristopherVR) ([48c0044](https://github.com/ChristopherVR/docx-viewer/commit/48c0044ba1dadff52cd37460b440d1d9d6805ed1))

### Chores

- **types:** Enable exactOptionalPropertyTypes (by @claude) ([6f46221](https://github.com/ChristopherVR/docx-viewer/commit/6f4622160f37ae94a3bb5fa50710456b798dcaab))
- **types:** Enable noUncheckedIndexedAccess; keep test-support out of release builds (by @claude) ([203b289](https://github.com/ChristopherVR/docx-viewer/commit/203b289f0e8ca5d877cc6ff990ebc35755a853a3))
- Renamed ooxml packages [ci-skip] (by @ChristopherVR) ([3e75728](https://github.com/ChristopherVR/docx-viewer/commit/3e757282589b0327b90657d0d4c4e9350ce5025a))

### Other

- Interrupted parity workstream (see docs/outstanding-work.md) (by @ChristopherVR) ([b4d3e44](https://github.com/ChristopherVR/docx-viewer/commit/b4d3e44463195e949316d3ac6df7bf9137485b4a))
- Interrupted parity workstream (see docs/outstanding-work.md) (by @ChristopherVR) ([3cddda1](https://github.com/ChristopherVR/docx-viewer/commit/3cddda15ca30ac85612049ae80d63d947a230470))
- Interrupted parity workstream (see docs/outstanding-work.md) (by @ChristopherVR) ([98b3036](https://github.com/ChristopherVR/docx-viewer/commit/98b3036664d3dedccfeb36dcbd9c99e7826795ec))
- Interrupted parity workstream (see docs/outstanding-work.md) (by @ChristopherVR) ([52332bf](https://github.com/ChristopherVR/docx-viewer/commit/52332bf134d1c30a6ba63f7c61abbd79dad4b053))
