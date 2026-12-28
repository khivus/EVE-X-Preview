# Hybrid Settings

The built-in editor and Modern Settings share the AutoHotkey model, migrations,
validation and persistence. Keep new field definitions in SettingsSchema.
Build-Release.ps1 exports portable metadata and embeds it and the AHK host in
the Settings executable. Fonts and current translations come from the running
environment. No fourth executable needs to be distributed.

## Ownership and compatibility

HybridTransport negotiates `engineVersion = 2` through [bridge v1](settings-bridge.md).
A runtime without this capability or with a different release uses the v1
session path. Extended messages have a 32 MiB limit. Legacy messages retain
the 4 MiB limit.

* Online, the runtime supplies a draft and holds the editing lease. The
  dedicated AHK engine edits a private copy. Live commands still go to the
  runtime. Apply validates the draft and sends it to the runtime for the
  final merge, validation and write. Retry an uncertain Apply using the same
  request identity to avoid a second commit.
* Offline, the engine can commit under the installation lock. If runtime
  availability changes, reconnect with the retained draft. SettingsStore
  checks disk changes before replacing the file. Conflicting edits require
  resolution. The JSON format stays the same.

## Editor behavior

Avalonia keeps unfinished input locally. After a debounce, ordinary scalar
and group member edits use revision-checked stage requests. Complex changes
can still transfer a snapshot. Background validation rejects stale results.
The validate-section implementation currently caches whole-draft validation.
The editor keeps undo and redo history in memory and synchronizes changes with
the engine. Tables create controls for the viewport and a small buffer.

Modern Settings checkpoints accepted changes and unfinished input under
`%LOCALAPPDATA%\EVE-X-Preview\Drafts` by installation identity. Reopening
recovers the checkpoint. Apply or explicit discard clears it. A forced exit
before the delayed checkpoint finishes can lose the most recent input.

## Verification

Build-Release.ps1 runs packaged offline and online probes in isolated
installations. The online fixture simulates a lost acknowledgement, checks
for one commit and records restart intent without starting the desktop app.
Settings_Bridge_Test.ahk covers model parity and persistence conflicts.

For the Stage 2 test build, the seven-edit benchmark on a 1,009-member
group measured median request handling and serialization of 158.23 ms with
v1 snapshots and 16.54 ms with engine patches. Mean replies were 1,278,280
and 352 bytes respectively. The snapshot history grows over the run.
These figures exclude transport, rendering, debounce and background validation.

Before release, test in a separate installation with a copy of a large profile.
Scroll and reorder rows across the viewport boundary, check keyboard focus
and undo, then switch clients in both directions with an unsaved edit.
Apply and reopen in the built-in editor to check the saved order and bindings.
Check scaling on multiple displays and repeat with the runtime initially closed.
