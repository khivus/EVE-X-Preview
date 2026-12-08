# Statistics

Open **Statistics â†’ Usage statistics** to view saved totals, filter them, or scan archives manually. Those controls work with live collection off. To track new activity while EVE-X-Preview runs, turn on **Collect live statistics**, then apply and restart. Lifetime counters are saved under `%LOCALAPPDATA%\EVE-X-Preview\Statistics` about once per minute when they change and on normal exit.

The switching combo uses confirmed changes of focus. A gap greater than five times the current profileâ€™s group shortcut hold delay starts a new combo. Character launches count thumbnail creations, including thumbnails created again after a restart. The saved character count deduplicates names across profiles, thumbnail and client positions, character shortcuts, groups, colors, custom names, protection lists, visibility, and monitoring settings.

## Log collection

With live collection on, the app records switching and launch activity and uses the enabled alert, DPS, and Local monitoring features to count observed records. **Collect all supported log events live** also works with alerts or log monitoring off. In that mode a background worker checks new and changed game and chat logs about once a minute and indexes supported records from the time the app started. Manual archive scans fill in earlier records without double-counting the live results. The **Live monitoring** section shows the appâ€™s observed totals separately from the indexed game and chat records.

Choose **Stop archive scan** to save progress and pause scheduled scans for the current run. **Scan all logs** continues from saved file positions and checks for new files or appended records. The dashboard shows when it loads checkpoints, finds files, scans records, and prepares totals. Once the file count is known, it shows the percentage, unreadable files, and estimated time remaining. Filters use the latest completed dashboard snapshot and remain available during later scans.

The worker writes its phases, counts, and errors to `%LOCALAPPDATA%\EVE-X-Preview\Statistics\scan.log`, with one rotated copy. The scan log contains no chat text or game records.

## Read the dashboard

Select a character and a date range. Dates are in EVE's UTC log time. **Last session** selects the latest indexed game log for each selected character and excludes chat. The 7-, 30-, and 365-day views include today. App counters such as switching and launches are lifetime totals.

Monitored files and archive scans share one index, so rereading a file through a different collection mode does not add its records again. A copy in a separate file or the same chat message in multiple clients' logs can still appear more than once. The first scan on this build prepares the compact dashboard snapshot from saved checkpoints. Older files with totals only are read once to populate date and character filters.

Peak incoming and outgoing DPS use each character sessionâ€™s highest rolling 10-second damage total divided by 10. Peak alpha strikes track the largest single logged hit in each direction. The all-characters view shows the highest individual peaks. A window that spans midnight belongs to the UTC day of its last hit. Run an archive scan once to calculate the new combat peaks for previously indexed logs.

Mining totals come from explicit quantities in the logs and show units of each material, including harvested gas and named residue. Separate unattributed residue messages are shown on their own because they do not name a material. The index stores file paths, character names, offsets, and aggregate counts. It does not store chat text.

**Overall Statistics** shows the unique characters in your saved configuration and the earliest indexed session with an event in a game or Local chat log. The UTC date covers the whole indexed archive, regardless of filters.

## Playtime

Playtime estimates use each character's session start and latest complete timestamped event in the game log or Local chat log. Quiet time after the last recorded event cannot be measured. Run **Scan all logs** once to backfill existing archives. Later scans reuse saved endpoints and update them as logs grow.

Total Playtime counts time with at least one selected character online. Total Character Hours adds the individual character totals. Multiboxing Time counts time with at least two characters online. Peak Online Characters shows the highest simultaneous count, and Average Online Characters divides Total Character Hours by Total Playtime in hours. Overlapping records for the same character count once.

UTC date filters clip sessions at midnight at the beginning of the selected period. For playtime, **Last session** shows each selected character's latest estimated session and uses both log sources.

## Logistics, fleet activity and locations

Logistics shows armor repaired, shields boosted and hull repaired (including records named structure repairs), separately for amounts given and received, plus the number of logistics records (including zero-amount records). Fleet activity counts “Following … in warp”, “Regrouping” / “Regrouping to …”, and exact “Please wait...” notifications. These are logged records rather than deduplicated fleet commands.

The most appearing module counts named weapons/drones in combat hit records, remote repair/boost modules, and modules named in “External factors are preventing…” notifications. This measures appearances in supported log messages, not activation cycles.

The top 10 systems counts “Channel changed to Local” entries in chat logs, so it measures recorded visits, not time spent in a system. Repeated visits and the same visit recorded by several characters each count. Last session excludes chat, so system rankings are empty for that filter.

With All characters selected, each combat peak shows its winning character independently; the module and system rankings show the character with the most records for that entry. Tied characters use the first indexed character. Character and UTC date filters apply to all these statistics. Run Scan all logs once to backfill older checkpoints; the scan replaces their aggregates without adding duplicates. Only aggregate names and counts are saved, not chat messages.

## Character leaders and drones

All characters shows a top character for every indexed combat, travel, activity, logistics, fleet and mining total, as well as each combat peak and ranking. Game log counts are a proxy for logins (one indexed file per session); copied files can inflate them. Character leaders obey the selected UTC date range. With a single character selected, leader captions are hidden. A tie uses the first indexed character with that value. Zero totals have no leader. The saved-configuration character count is an inventory total, so it has no individual winner.

Live switching, thumbnail, alert and monitoring counters now persist character contributions. Older lifetime app totals cannot be attributed retrospectively: leaders use only activity collected since this update. Counters without character history show that explicitly. The longest switching combo is attributed to the character receiving focus on the final switch.

Drone and fighter names come from official ESI universe categories 18 and 87 (snapshot 2026-11-21), embedded for offline use. Ogre and other drone variants are ranked separately from modules, using the previously indexed combat names without another archive rescan. Rankings measure appearances in supported combat and notification records, not activation cycles.

## Command and mining bursts

Burst statistics include all module types whose notifications say they applied bonuses to fleet members: armor, shield, skirmish, information and mining bursts, including named variants. Each matching notification counts as one application. Recipient applications sums the number of members in each message; repeated recipients count again. The maximum is the largest number affected by a single recorded application, never a sum of daily maximums.

In All characters, the name beside recipient applications is the combined boosting leader across all burst types, ranked by total recipient applications. Burst applications and the single-application maximum have their own character leaders. Most used burst type ranks module names by application count. Successful burst notifications also contribute to the module usage ranking. Filters apply as usual. Run an archive scan to backfill older checkpoints without double-counting.

## Ranking tables

The most used burst type is a single metric alongside the other Command and mining bursts totals. Other rankings (modules, drones/fighters, systems and mined materials) default to five rows. Each Show dropdown offers 5, 10, 25, 50, 100 or All. Selections are retained independently while this settings window is open, including across filter changes, refreshes and page navigation. If more than ten rows are displayed, only the rows scroll inside the table; its title, dropdown and column labels remain visible. Statistics cells cannot be selected. Run an archive scan after this update to replace older module/drone names that accidentally included structure names containing a dash.

## Combat counterparts

Combat totals shows damage and misses. Combat peaks shows the largest hits and rolling DPS. Damage totals show the source/target contributing the most damage across the selected logs. Incoming and outgoing misses are counted separately and show the source/target with the most misses. Combat counterpart names are the names written by EVE and can include NPCs, structures, ships and corporation tags, not only player names.

Alpha shows the counterpart for the largest single hit. Peak DPS shows the largest contributing source/target in the winning rolling ten-second window; the full DPS value can include other counterparts. Contributions are retained across scan checkpoints and midnight. Character captions still identify the controlled character leading each statistic. Run Scan all logs once to backfill counterpart and directional-miss data in older checkpoints. Subsequent scans skip unchanged files and resume appended records.
