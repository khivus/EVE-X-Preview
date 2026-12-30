# Changelog

## v1.7.1.5

### Changed
* Modern Settings handles large character lists more smoothly and supports undo, redo and recovery of unfinished edits. Both editors share the same settings logic.

### Fixed
* Applying settings preserves unrelated changes and warns when another edit conflicts with yours.
* Fixed false save conflicts affecting shortcuts such as Ctrl+Alt+Shift+F3. Improved handling of special characters, numeric values and case-only edits.
* Pending edits stay with the correct profile when its name contains a vertical bar.

## v1.7.1.4

### Changed
* EVE-X-Preview starts and switches profiles faster with large configurations.
* Cycling through character groups and jumping to the first available character are faster when most members are logged out. The app checks which clients are available again before switching.
* Large non-EVE application groups switch faster, especially when many applications are closed.
* Settings opens faster and spends less time checking and applying changes. The modern editor also uses less processing time while idle.
* Large batches of thumbnails start in smaller groups to keep the app responsive. Save Client Positions now runs in the background while minimized clients are restored.

### Fixed
* A missing window title in a non-EVE group could prevent switching to another available window. Switching now checks both the application and the window title.

## v1.7.1.3

### Changed
* Scan all logs includes the `old` subfolder of the game-log directory and counts a session only once when its log is archived.

### Fixed
* Scan all logs counts a game log copied back from `Gamelogs\old` only once and corrects totals if both copies were already counted.

## v1.7.1.2

### Added
* Playtime Statistics estimates total and per-character playtime, combined character hours, multiboxing time, and peak and average online characters. Uses historical game and Local chat logs with the existing character and date filters. Run Scan all logs once to backfill older records.
* Overall Statistics shows the start of indexed EVE log history in UTC beside the unique saved character count.

### Changed
* Playtime appears first. Statistics uses smaller groups and aligned columns, with comma separators for large values and playtime rounded to whole hours.

### Fixed
* Statistics keeps its scroll position during refreshes and when the settings window regains focus.

## v1.7.1.1

### Added
* Optional character list with custom columns and rows, drag ordering, sorting, system names and event alerts. Supports themes and profile inheritance.
* Repair statistics for armor, shield and hull.
* Fleet-message counts and separate module, drone and fighter rankings.
* Command and mining burst totals, recipients and rankings.
* Character and system rankings, combat details, and incoming/outgoing miss counts.

### Changed
* Settings categories now have icons.
* Rankings show five entries by default, with adjustable list size and scrolling.
* Clearer burst details, compact DPS values and simpler statistics layout.
* Renamed the scan button to Scan all logs and clarified saved scan progress.

### Fixed
* Corrected structure names being counted as modules; rescan to update older records.

## v1.7.1.0

### Added
* Optional lifetime statistics for switching, character launches, alerts, and saved characters.
* Live log counters and resumable manual or background scans of EVE game and chat logs.
* Character and date filters, peak DPS, mining and gas totals, and archive scan progress.
* One statistics collection setting, with scan phase logging and recovery from busy checkpoint files.
* Optional live collection for all supported game and chat events, independent of alerts.
* Peak incoming and outgoing alpha strikes, plus rolling 10-second peak DPS.
* Russian interface for the tray and both Settings editors.

### Changed
* Missing or incompatible updaters are downloaded from the latest stable release (#22).

### Fixed
* Saved statistics, filters and archive scan controls work with live collection off.
* Statistics keeps the character selector width stable and the Refresh button steady during polling.
* Character and date filters use a compact snapshot and update during archive scans.
* Modern Settings displays installation errors and allows retrying (#22).

## v1.7.0.8

### Added
* Rapid-switch input diagnostics and regression checks for client targeting, held modifiers and key releases (#20, thanks to @S0CT).

### Changed
* Reduced foreground activation delay during rapid client switching, helping the next key reach the intended client (#20).

### Fixed
* Built-in Settings no longer raises a destroyed-control error when a control disappears during painting (#20).

## v1.7.0.7

### Changed
* Shared character-group shortcuts prioritize Next/Previous when that group has an available character, falling back to First available character when it does not.

### Fixed
* Rapid changes in the modern Settings editor are saved in order instead of being silently skipped or reverting after a refresh.
* Table selections have an opaque tint and clear outlines in every modern Settings theme; selected text and dropdown items use contrasting text colors.
* Character shortcuts, Character groups and Quick Group pages explain shared-shortcut priority, including direct character shortcuts and the Quick Group override.

## v1.7.0.6

### Added
* Per-profile DPS display order under Monitoring & alerts → DPS: Incoming first (default) or Outgoing first, including compact labels (#19).

### Changed
* DPS text and the optional incoming damage-mix percentages scale down to fit smaller thumbnails.
* DPS switches to shorter labels and k/m/b values (thousands/millions/billions) when full text would be too small. Enlarging the thumbnail restores full labels and whole-number values.
* Active DPS takes priority over system and event text when thumbnail space is limited; the character name keeps priority.

### Development
* Held-thumbnail refresh tests no longer depend on synthetic keyboard input and check timer scheduling and real DWM refresh calls.
* Updater tests report subprocess phases, exit codes and durations, with bounded waits and cleanup on timeout to prevent test hangs.

## v1.7.0.5

### Changed
* Updates install the full portable package, including Settings and updater executables, with rollback on failure and offline recovery before downloads.

### Fixed
* Event sounds reuse prepared audio output, reducing playback startup delay.
* Rapid table-cell clicks no longer lose editors or leave mouse capture stuck.
* Built-in Settings descriptions and labels stay within panel bounds.

## v1.7.0.4

### Added
* Five rotating startup settings backups, retained migration/recovery copies, backup-folder access and first-ever recovery guidance with support links.
* Separate EVE-switching/all-hotkey pause controls, brief command confirmations and a configurable border-clearing delay when leaving EVE.
* Unapplied-change counts, disabled-setting explanations and automatic reconnect with up to five attempts.

### Changed
* Settings editor downloads install directly beside the app and launch automatically. App updates refresh an installed editor; all executables share the release version.
* Profile creation has grouped inheritance presets and pinned name/actions. Inherited settings support editing Default in place.
* Event options sit below the table; Sound library explains assignment inheritance. Monitored characters owns its filter and list under one source.
* Quick Group takes shared-key priority only with available members. Group hold delay accepts 30 ms. Off-screen recovery stays in Layout; the optional Pause Live Previews tray entry defaults off.

### Fixed
* Independent gesture assignments, accurate conflict links/warnings, installed default fonts, and retained profiles/scroll positions through Apply and reconnect.
* Immediate theme updates, smoother navigation, centered search clearing and consistent numeric, slider, folder and disabled-color controls.
* Foreground thumbnails refresh during held switching, while preserving the restored v1.7.0.3 switching core.

## v1.7.0.3

### Added
* Optional C# / Avalonia settings editor alongside the built-in AHK editor, distributed as one self-contained executable with shared settings validation, profiles and inheritance. Choose Automatic, Modern or Built-in settings; the tray detects the modern editor and falls back to the built-in editor when needed. Both editors check for updates quietly and offer a download link for the latest published settings editor.
* Additional settings themes shared by both editors: Graphite (neutral gray), The Matrix, Kitsune, Synthwave and Cyberpunk.
* Recover off-screen thumbnails from the tray menu or Thumbnails → Layout. Moves partially or fully off-screen thumbnails back to the nearest connected display, preserving their sizes. Thumbnails fully visible on any monitor, including across adjacent displays, stay in place.

## v1.7.0.2

### Changed
* Apply & restart reopens Settings at the same page, window size and scroll position.
* Monitored characters includes the monitoring and character-filter switches, shared with Log sources.

### Fixed
* Opening Settings with an existing #hex or RGB border color no longer causes an Invalid option error.
* Settings scrollbars share the main pane's drawing and dragging behavior, including sidebar navigation, tables, text fields and dropdowns.
* Shortcut conflicts are grouped by shared key in a consistent, scrollable window.
* Recognise Drifter battleship pilots as NPCs (#14 thanks to @thelonewolfk)

## v1.7.0.1

### Fixed
* Settings buttons and page changes no longer briefly remove the taskbar icon, lose focus or disturb the order of open windows. Owned settings editors also stay visible while their layouts update.

## v1.7.0.0

### Changed
* Rebuilt Settings with seven navigation areas, search, keyboard help and a resizable layout that remembers the selected page and scroll position.
* Settings stay in a draft until Apply & restart. Discard and close protection help prevent accidental changes or lost edits.
* Assignment tables support spreadsheet-style editing, cell and range selection, copy/paste, keyboard navigation and removal Undo. Dedicated editors cover character shortcuts, labels and colors, client exceptions, groups and application matching.
* Profile inheritance is controlled per subsection, with an option to edit Default in place. Editing a profile and activating it are separate actions.
* Redesigned event-sound settings with a shared sound library, per-event controls, advanced playback and batch assignment tools.

### Added
* System, Light and Dark settings themes with immediate preview.
* New-profile inheritance presets: use a saved Default template, inherit everything or customize every subsection.
* Automatic background update checks when opening Settings, with an update notice linking to About and updates.

## v1.6.2.1

### Added
* Short tooltips explain every setting, with help on labels, controls and event-sound options.
* Random thumbnail names with an editable per-profile list and a Reshuffle preview labels button under Thumbnails / Labels. Turning anonymization off restores the usual labels.
* A thumbnail position and size lock, with optional tray shortcuts for both locking and anonymization.
* An option under Switching / Keyboard shortcuts to control whether switching hotkeys work while extra modifier keys are held (automatic `*` prefix).
* Time between window and focus checks under Application / Advanced to adjust how often client windows, focus and title changes are checked.

### Changed
* Settings pages now scroll within the right pane, with category headings pinned at the top. Controls use consistent labels, units, ranges and dependency hints.
* The README now links to separate setup and usage guides in `docs/`. The changelog is now `Changelog.md`.
* Application icons now live in `res/`; source and compiled builds use the updated paths.

### Fixed
* Active thumbnail borders now clear when EVE loses focus, including after event or group updates. Background updates no longer restore the active highlight.
* Shift Logged In Thumbnails now handles login and character-title changes without stacking previews. Saved positions stay reserved during startup, and unsaved thumbnails move aside when a saved position is restored.
* About-page buttons fit within the settings pane without adding an unnecessary scrollbar.

# v1.6.2.0

### Added
* Per-profile thumbnail capture exclusion (#12 thanks to @ShannaAlabel).
* Quick Group and disabled status survive logout and relogin in the same client window, with separate default-on settings in Thumbnails Interactions.

### Fixed
* Fixed "Gui has no window" errors from system-color and DPS updates while closing or replacing thumbnails.
* Close-all protection for Quick Group and disabled clients follows the window through login-screen title changes.

# v1.6.1.6

### Changed
* DWM auto-pause consistently defaults to off for profiles without a saved preference.

### Fixed
* Preview text follows saved thumbnail sizes, and overlays are restacked after client activation.
* Minimized clients get previews at startup without being restored; maximized and borderless images remain uncropped during preview resizing.
* Group and previous-window activation safely handle clients with missing saved positions.

Thanks to @thelonewolfk for contibuting (#10).

# v1.6.1.5

### Added
* Offline Markdown changelog in About, shown automatically after updates.
* Compact sidebar status for saved settings and update checks.

### Changed
* DWM auto-pause is now disabled by default.

### Fixed
* Client position restoration no longer blocks thumbnail startup or minimized-client activation.
* Consistent Settings spacing. The changelog always opens at the top.
* Updater cleanup no longer delays startup.

# v1.6.1.4

### Added
* Optional WAV/MP3 event sounds, with a shared library, playback tests and bulk event assignment. Sounds work even when visual alerts or thumbnails are hidden.
* Master, per-sound and per-event volume controls from 0 to 300%, without changing Windows volume.
* Up to 16 simultaneous event sounds and a configurable repeat timeout. Defaults: one sound at a time and 2000 ms between repeats of the same file.
* Test Thumbnail in the Settings sidebar: move, resize and preview fonts, colors, borders and sample overlays without affecting real clients or saved positions.
* Color pickers beside Settings color fields.
* Inline hotkey recording and duplicate-binding warnings.
* Separate event and active border rings, with a choice of layer order or the existing combined border.

### Improved
* Volume sliders use 5% steps; adjacent fields accept exact percentages.
* Clearer Monitored Events rows, with aligned labels, options, colors and sound buttons.
* Window-switching hotkeys work while additional modifier keys are held.

### Fixed
* Double borders no longer overlap thumbnail text.
* Settings panels no longer overlap or clip at display scaling such as 125%.
* Removing sounds or changing event settings while Test Thumbnail is open no longer causes errors.
* Diagnostic logging recovers from memory shortages. Access-denied foreground lookups no longer flood the log.

# v1.6.1.3

### Added
* Profile activation hotkeys in Settings, available even when EVE is closed.
* Independent shifting for logged-in thumbnails without saved positions. Saved positions keep priority.
* Optional system-name colors: characters in the same system share a color. Disabled by default.

### Improved
* Settings are saved before a required restart.
* Copying a profile keeps settings independent and clears its activation hotkey. Renaming preserves current edits and the hotkey.

### Fixed
* Local-chat discovery no longer fails when background workers replace files being read by the app.

# v1.6.1.2

### Fixed
* Login-screen thumbnails shift on the configured monitor, including secondary monitors with negative coordinates. Off-screen start positions are clamped to the nearest monitor.
* Corrected vertical-first shifting directions (#9, thanks to @thelonewolfk).

# v1.6.1.1

### Improved
* Game and Local-chat log discovery runs in the background, keeping Settings, tray actions and thumbnail movement responsive during large scans.
* Cached log headers and shared session indexes reduce repeated scanning. New sessions are detected without detaching quiet sessions.
* Bounded live log reads prevent long sessions from freezing the app. Thumbnail dragging pauses timers until release and avoids redundant moves.

# v1.6.1.0

### Added
* Auto-Pause on DWM Failure in Other, enabled by default. Live previews pause after a DWM error or Windows composition change, while hotkeys remain available.
* About shows the pause reason. Resume previews manually when the display is stable.

# v1.6.0

### Added
* Quick Group sorting by added order (default) or character name, selectable in Thumbnails Interactions.
* Configurable hotkeys to pause/resume live previews using the About button action and to exit EVE-X-Preview.
* Always-on bounded program diagnostics, with Show Log and Export Log in About, rotating disk logs, and automatic snapshots on script and DWM errors.
* Pause/Resume Live Previews in About. Pausing unregisters DWM thumbnails while retaining existing hotkeys; resuming respects the selected creation speed.
* Optional Slow Thumbnail Creation in Other, above Switch Language to English on Error. Disabled by default; changing it applies immediately without requiring a restart.
* Diagnostics for settings recovery, activation results, display notifications, runtime DWM/window activity, update checks, and updater download/replacement/relaunch steps.
* Separate Misses options beside Neuts on the compact Player attack and NPC attack rows, enabled by default.
* Automatic background update checks when Settings opens, with a sidebar notice only for newer stable releases. Pre-releases remain available for manual installation in About.
* Incoming and outgoing DPS monitoring with independent thresholds and an adjustable rolling average (default 10 seconds). It shares the game-log reader, monitoring interval and character selection, and works without event alerts enabled.
* Optional incoming EM/thermal/kinetic/explosive damage estimates from bundled drone, missile, fighter and smartbomb profiles, with unknown damage shown separately.
* Custom thumbnail names in Thumbnails Visuals: pair character names with displayed names in two columns, with an Import from Launched button. Names are saved per profile; blank replacements keep the original name.
* Current-system tracking from Local chat logs. The system stays at the bottom of each thumbnail, with active event text above it. Tracking is optional and works independently of combat monitoring.
* Separate Neuts checkboxes for Under Attack By Player and Under Attack By NPC. Incoming energy neutralization is identified by the red GJ amount; outgoing neutralization is ignored. Both options default to off.
* Ignore player smartbomb damage option in Monitored Events, enabled by default.
* Quick Groups, with a custom color, activation hotkey, and an option to exclude their characters from other groups.
* Hotkeys to switch to the previous EVE window, cycle through all logged-in characters, and activate the first launched character in a hotkey group.
* Hide Thumbnail and Quick Group Resets Position options in Thumbnails Interactions.
* Don't Close Disabled Clients and Don't Close Quick Groups Clients options.
* Undocked from NPC Station monitored event. EVE only logs this undocking notification for NPC stations.

### Improved
* With Slow Thumbnail Creation enabled, preview startup and restart wait three seconds, require stable nonzero source dimensions for 500 ms, and process one queued source every 150 ms. Disabled mode creates all ready previews in the current poll. Failed previews retry independently with increasing delays capped at 30 seconds, without permanently stopping recovery or delaying healthy previews.
* Game-log attachment skips unrelated character headers when the character ID is known. If monitoring falls behind by more than 256 KB, it skips to the recent tail and resets DPS totals instead of processing the full backlog.
* Thumbnail updates skip unchanged geometry and visibility, and startup no longer repeatedly shows every existing preview when adding a new one.
* Update checks no longer block the application while waiting for GitHub. Results are cached for five minutes; Check Updates bypasses the cache. Checks time out and report connection errors in About without a popup.
* Expanded general NPC recognition with 6,855 distinct English names from EVE Ref's Entity dataset, covering 7,386 entity types. Name maps are initialized once and reused without runtime downloads.
* New profiles can copy settings from the default profile.
* Corrupted settings recovery: prompts before backing up invalid EVE-X-Preview.json, recreating default settings, and reloading.
* Local chat monitoring reads the latest system on startup, follows new sessions, handles partial writes and UTF-8/UTF-16 logs, and clears the displayed system on logout.
* Update progress is shown in both settings and the updater, with an administrator-rights check before updating.

### Changed

* Release and pre-release installation buttons allow both upgrades and downgrades, and are disabled when the target version equals the installed version, no target is available, or a check is running.
* General NPC detection now uses exact, case-insensitive Map lookups instead of matching name fragments. Faction, officer and capital lists retain their existing names and event priority.
* Thumbnail interactions now use configurable input combinations through OnMessage handling.
* Event messages use a separate bottom text line instead of being appended to the character name. The line moves above the system name when tracking is enabled and uses the existing thumbnail text styling.
* Chat Logs and Game Logs directory settings now share the same layout and automatic detection: leave either field blank or select a custom folder. Detected paths do not fill in the settings fields.

### Fixed
* Profile changes from the tray menu now save atomically before reloading, even when character startup schedules another settings save. Invalid hotkeys caused by a temporary keyboard layout change are retried once in English and logged if still invalid, without restarting the program again.
* Closing a client no longer reports an invalid DWM thumbnail handle as an error when its source or destination window has already closed. Unexpected unregister failures remain logged.
* Client-close cleanup continues for other clients after an individual failure and always re-enables future cleanup. Closed previews are removed from interaction and group maps without redrawing their borders.
* Foreground polling tolerates missing or closed windows during focus changes, clears stale process information, and avoids duplicate diagnostics for already logged timer/message errors.
* Show Log now creates its text control before loading the snapshot, preventing "Can't create control" errors with large diagnostic logs.
* Corrected the DWM visibility/client-area structure offsets, validated DWM results, and released partial thumbnail resources on failures and shutdown.
* Group switching skips active-window retry delays unless a recent activation into that group is still awaiting focus. Preserved logout titles no longer replace the actual foreground window handle.
* Blood Raiders Stronghold is now recognized by its combat-log name, so its neutralizers use the NPC attack option.
* Neuts options now recognize incoming Nosferatu drains (`energy drained to`), including signed GJ amounts, while ignoring capacitor gained (`energy drained from`).
* Fixed FOB NPCs being classified as players when combat logs use Blood Raiders <ship> names instead of diamond-prefixed type names. Added exact aliases for known diamond NPC types, including support for the Guristas <ship> form.
* Check Updates is disabled during an active check, and duplicate requests are suppressed.
* Source builds read the application version for update comparisons instead of falling back to version 1.0.0.0.
* Player names containing NPC name fragments no longer trigger NPC classification.
* Combat-log parsing extracts the entity name from neutralization messages containing both hull and name fields, and correctly identifies targets in missed-shot messages with formatting tags.
* Small thumbnails prioritize the full wrapped character name over event text. Event text is hidden when a complete line cannot fit below the name and returns when space is available.
* Restored thumbnail scaling before first focus (#5, thanks to @ShannaAlabel).
* Monitoring now starts when only attack events are enabled.
* Missing game-log folders allow discovery to retry without opening a folder picker, and changing folders no longer reuses cached paths from the previous directory.

### Other changes
* Added automated update-check coverage for stable-release filtering, version comparison, caching, duplicate requests, timeouts and HTTP errors.
* Moved NPC data into a dedicated NPCDatabase module with a generated name dataset, a PowerShell refresh script and maintenance instructions.
* Added regression coverage for exact NPC matching, player-name collisions, special-event priority, shared maps and combat-log parsing.
* Restore Client Positions is also available in Client Settings, in addition to the tray menu.
* Added Max Active Window Retries and Active Window Retry Interval settings for active-window group detection.
* Added a warning when the settings file comes from a newer configuration version than the program supports.
* The updater now runs from the Windows TEMP folder.
* Added automated coverage for custom names, thumbnail text layout, combat filters, Local chat tracking, and log-directory detection, plus a headless test-runner option.

# v1.5.2

### Changes
* Added Debug Mode functionality for enhanced troubleshooting and runtime inspection.
* Commented out hotkey capture buttons and related logic in settings.
* Improved error handling and expanded debugging output across the entire application.
* Added additional safeguards to detect game lag during cycle execution, with automatic reset of cycle group and index to 1.
* Prevented thumbnail preview images from resetting when “minimize inactive clients” is enabled during character switching.
* Improved monitoring stability, faster initialization, and more reliable file reconnection logic.
* Performed general bug fixes, code cleanup, and performance optimizations.
* Introduced per-character offset when connecting to game log files to reduce lag during multi-character initialization or app reload.
* Fixed an issue where resizing or moving a thumbnail would incorrectly affect the associated game client window.
* Improved settings persistence logic to prevent rare cases of settings file corruption or deletion.
* Unexpected errors now trigger the default AHK error dialog, including class, function, and code context for improved reporting and debugging.
* Updated various settings labels and message popups for clarity and consistency.
* Changed some default settings values.

# v1.5.1

### Changes
* Customizable tray menu items.
* Added color previews to color imports.
* Added hotkey capture button to every edit box for hotkey import.
* Added override override (disable override) for each profile if default profile overrides settings group.
* Added Click through thumbnails toggle and hotkey (credits to @CJKondur).
* Added Non-EVE Application hotkey and groups switching support.
* Added dont close active client for close all active clients.
* Added hotkey to disable char in hotkey group by shift+clicking it.
* Added Show Thumbnails Always on Top and Don't close active client to tray menu items.
* Rewrited about page.
* Rewrited updating logic.
* Added Game Logs Monitoring with supported events:
    * Stopped Shooting,
    * Under Attack by Player,
    * Under Attack by NPC,
    * Engaged With Faction BS NPC,
    * Engaged With Officer NPC,
    * Engaged With Capital NPC,
    * Warp Disrupted,
    * Decloaked,
    * Gate Jumped,
    * Convo Request,
    * Fleet Invited,
    * Fleet Warped,
    * Fleet Regrouped,
    * Conduited,
    * Crystal Broke,
    * Mining Stopped,
    * Mining Bay Is Full.

This feature does not violate the EULA or ToS, but it is neither endorsed nor supported by CCP. Use at your own risk.
Enabling more options decreases performance. The effect increases with the number of characters currently being tracked.

### Other
* Settings restarts program only when they changed.
* Added migration that changes all character names with prefix "EVE - ". This needed for Non-EVE apps working together with usual eve windows.
* Wider some edit boxes.
* Removed direct character hotkeys from default override.

# v1.5.0

### Changes
* Redone all settings GUI.
* Added override settings from default profile to all others.
* Added Update All Thumbnails button that updates all thumbnail sizes to default one.
* Added Auto Save Thumbnail Positions.
* Added Report Bug button that opens GitHub issues.
* Added buttons to import characters names from launched game windows.
* Added Rename profile button.
* Added Keep Hotkey Group Position.
* Added customizable Hotkey Groups Hold Delay with default 100 ms and minimum 75 ms.
* Added Hide Thumbnails toggle in tray menu and hotkey to it.
* Added Exclude from Closing profile settings group and Hide Thumbnails on Lost Focus setting in tray menu.

### Other
* Improved update checking logic.
* Optimized some functions.
* Moved Exclude from Closing to Client Settings group.
* Moved Preserve Hotkeys on Logout to Hotkeys Groups.
* Simplified + optimized windows switching logic.

# v1.4.1 and earlier

{Setting Name} = {Default Value}. {Description}.
### Hotkeys and Management
* __Cycle Login Screens – Hotkey__ = _Empty_. Login (character selection) screen windows sorted by process time (powered by __*bubble sort!!!*__). 
* __Login Screen Cycle Direction__ = _Old->New_. Direction for Cycle Login Screens. Old->New means the first window launched will be the first in the list and other way around.
* __Close Active EVE Window – Hotkey__ = _Empty_. This hotkey closes active EVE client.
* __Close All EVE Windows – Hotkey__ = _Empty_. This hotkey closes all EVE clients.
* __Reload EVE-X-Preview – Hotkey__ = _Empty_. This hotkey reloads EVE-X-Preview.

### Thumbnail Settings
* __Hide Thumbnail for Active Window__ = _False_. When you activate the EVE window, its thumbnail will be hidden.

### Shifting Thumbnails
* __Shift Thumbnails on Login Screen__ = _True_. When a new thumbnail is created it shifts from the default position by a set amount of pixels.
* __Enable Thumbnail Collision Avoidance__ = _True_. When "Shift Thumbnails on Login Screen" is enabled, it checks for collisions in the next position, including width and height of thumbnails. Also it will fill "gaps" between thumbnails.
* __Thumbnail Shift Direction__ = _right->left, top->bottom_. There are all eight possible stack directions. If you "touch" the screen edge, it will shift in the second direction.
* __Thumbnail Shift Horizontal Step (px)__ = _0_. Horizontal step in pixels. If set to 0, the default thumbnail width will be used.
* __Thumbnail Shift Vertical Step (px)__ = _0_. Vertical step in pixels. If set to 0, the default thumbnail height will be used.

### Thumbnail Preservations
* __Preserve Hotkeys on Logout__ = _False_. When you logout of your character, program saves your nickname and you still can use profile hotkeys on these windows. It also removes it from the "Cycle Login Screens" group.
* __Preserve Character Name On logout__ = _False_. If enabled, your character name will still be visible on the thumbnail on the character selection screen after you logout.
* __Preserve Thumbnail Position on Logout__ = _True_. If enabled, thumbnail will keep position after logout.

### Other
* __Switch Language to English on Error__ = _False_. __*This feature may be unstable. If program repeatedly restarts, disable it.*__ If you have multiple languages on your PC, you may encounter the error "Invalid key name". This function switches the language to English, but disables a few error messages for hotkey registration.
* __Check for Updates on Startup__ = _True_. When program starts it compares version of app with [github latest release](https://github.com/khivus/EVE-X-Preview/releases/latest) version and if they are not equal it suggests to download and install update. All what user need to do is click "yes". After update, program will show message of successful installation.
* __About button__. Shows program version and developers.
* __Help button__. Opens link to [this page](https://github.com/khivus/EVE-X-Preview/blob/main/README.MD).

### Exclude from Closing category in Profiles settings
Settings for not closing windows when you use "close all EVE Clients" in tray menu or keybind.
* __Exclude on Login Screen__ = _False_. If True don't closes windows in login (character selection) screen.
* __Don't Close Clients__ = _Empty_. List of character names (case sensitive) divided by new line that don't need to be closed.

## Changes
* New version system 1.{Release}.{Pre Release}.{Hot Fix}. This is done to make "Check for Updates" feature possible.
* Reorganized and renamed Global Settings.
* Small Cycle Hotkey Groups optimization.
* "Hide Thumbnail on Lost Focus" setting now also hides thumbnails in login screen.
* Minimize Inactive Clients now also minimizes clients in login (character selection) screen. This can greatly improve performance on low-end PCs.
* Added profiling testing for optimization checks.
* Improved performance of main function by ~30-40%.
* Added "Hide Thumbnails on Lost Focus" toggle to tray menu (QoL).
