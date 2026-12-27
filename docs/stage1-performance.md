# Stage 1 performance and verification

Both builds report 1.7.1.4. The prerelease was built from `cfb503c`. The separate Stage 1 build includes `8a07074`, `8f18671` and `f604b13`. Keep all three executables from each build together. The modern editor embeds its matching offline settings host. Both editors retain the existing configuration format and Apply workflow.

## Same-machine comparison

The same `tools/Measure-Performance.ps1` harness ran against a clean source export of the prerelease and the Stage 1 sources. Use `-Source` to select the export and `-Config` for a read-only input. Run on a quiet desktop. The harness creates isolated copies and ten hidden windows at the end of each list. Each timing includes the hotkey availability check and target selection. One warm-up precedes 30 samples per scenario. Activation and hold delay are stubbed. The harness checks the exact HWND on each iteration.

Forward cycling in milliseconds with logout preservation off follows below. Index setup includes direct bindings and is paid once during registration.

| Entries | Profiles | Before median / p95 | Stage 1 median / p95 | Setup |
|---:|---:|---:|---:|---:|
| 10 | 1 | 0.108 / 0.127 | 0.108 / 0.160 | 0.03 |
| 50 | 3 | 0.211 / 0.273 | 0.119 / 0.156 | 0.06 |
| 200 | 7 | 0.292 / 0.484 | 0.134 / 0.185 | 0.54 |
| 1,009 | 7 | 0.681 / 1.625 | 0.137 / 0.201 | 1.87 |
| 5,000 | 15 | 3.250 / 7.915 | 0.143 / 0.229 | 13.73 |
| 10,000 | 30 | 6.365 / 15.916 | 0.142 / 0.159 | 25.87 |

With 10,000 entries and preservation enabled, reverse cycling went from 6.568 to 0.147 ms median. Entering from outside went from 14.805 to 0.140 ms. In the non-EVE group, 250 missing applications preceded one live target. Ten dispatches averaged 14.08 ms before and 0.48 ms after. The 10-entry forward median was unchanged and p95 increased by 0.033 ms. Short runs are sensitive to scheduling.

The seven-profile stress file supplied the following settings workload. The editor service includes metadata, begin and validation with response serialization. It excludes IPC, rendering and .NET startup. Validation, conflicts and merge use a change to the first member of a large group.

| Operation | Before (ms) | Stage 1 (ms) |
|---|---:|---:|
| Warm runtime configuration load, median of five | 59.29 | 61.78 |
| Editor service, median of three | 572.71 | 237.37 |
| Idle connection check | 262.73 | 0.15 |
| Full snapshot | 262.73 | 117.55 |
| Validate edited group | 467.51 | 46.14 |
| Detect conflicts | 408.11 | 14.24 |
| Merge | 386.82 | 15.20 |

The idle response shrank from 1,039,448 to 161 UTF-8 bytes including the terminator. Full draft snapshots remain available. Hosts advertise lightweight status and compact client state independently. Older clients still receive full snapshots by default. Validation rechecks live conflicts and pending work, and Apply forces full validation. Request retries replay frozen responses. Timer saves verify the prepared snapshot under the file lock.

The synthetic 30-profile loader measured 234.90 and 214.13 ms respectively, excluding registration. The separate 25.87 ms index setup offsets that difference. There is no clear additional startup gain in this comparison.

## Switching safeguards and remaining checks

Only the profile's configured order is indexed. Live titles, login screens, foreground and modifier state are evaluated again during switching. Quick Group and all-client cycling keep their dynamic order. The non-EVE lookup checks executable and title together and continues past a missing title. Large preview batches can span several polling intervals. Minimized client position capture proceeds sequentially while the application stays responsive.

96 distinct focused AHK checks passed. They include all 202 starting positions in both directions against the linear reference with duplicates and exclusions, pending activation retries, title changes, logout, direct priority, Quick Group, profile activation, closed clients, save races, validation, bridge retries, migration, preview queues, game logs, DPS, audio policy and statistics. Both packaged editor probes passed.

The full input-injection and desktop suite requires Windows Sandbox, unavailable on this machine. Use the following checks for live verification.

1. Use a disposable copy of the stress profile. Start each build separately and compare time to usable hotkeys and populated previews. Repeat profile changes in both directions.
2. Hold a modifier and alternate next and previous rapidly, then type in the intended client. Check focus, held modifiers, minimized restore and previous-window behavior. Follow [rapid switching verification](rapid-switch-testing.md) for isolated automation.
3. Log out one pack and log in another. Verify direct shortcuts, first-available fallback, disabled members, Quick Group, login windows and non-EVE groups. Check that closing a client leaves no stale target.
4. Save client positions with several clients minimized. Allow restoration to finish, then verify geometry after restart. Pause and resume previews during a large startup.
5. In each editor edit a group, undo, apply, reopen and verify inheritance and unrelated settings. Check modern-editor reconnect and offline Apply. Test with the older host and editor separately.

For live diagnostics launch the test build with the process environment variable `EVE_X_PROFILE=1`. Inspect the program log for aggregate counts, mean and peak timings. Activation confirmation measures when the program observes foreground focus, which can include a polling delay.
