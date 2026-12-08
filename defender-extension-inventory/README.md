# Defender extension inventory

Blog post: [Browser Extension Inventory: The Answer Was Hiding in Defender](https://emptygarden.info/browser-extension-inventory-defender/)

Four KQL queries for the Defender advanced hunting tables `DeviceTvmBrowserExtensions` and `DeviceTvmBrowserExtensionsKB`. Run them in **Investigation & response > Hunting > Advanced hunting**. These tables are not in Microsoft Sentinel.

| File | What it shows |
| --- | --- |
| [01-everything-by-install-count.kql](01-everything-by-install-count.kql) | Every extension in Edge, Chrome, and Firefox, with device counts, device names, and versions. |
| [02-browser-permission-name-counts.kql](02-browser-permission-name-counts.kql) | High and Critical risk permissions, grouped by permission, with how many extensions request each one. |
| [03-anything-not-on-your-allow-list.kql](03-anything-not-on-your-allow-list.kql) | Edge extensions that are not on your allow list, plus every Chrome and Firefox extension. |
| [04-which-ones-did-you-force.kql](04-which-ones-did-you-force.kql) | Tags each extension as **Policy** (you forced it) or **User** (someone added it). |

## Before you run queries 3 and 4

Replace the extension IDs with your own. The IDs in the files are from my lab's Edge policy:

- `oplgganppgjhpihgciiifejplnnpodak` Graph X-Ray (allowed)
- `hlepfoohegkhhmjieoechaddaejaokhf` Refined GitHub (allowed)
- `mfbcdcnpokpoajjciilocoachedjkima` iCloud Passwords (force-installed)
- `eimadpbcbfnmbkopoojfekhnkhdbieeh` Dark Reader (force-installed)

The strategy: manage extensions in Edge only, and block all extensions in Chrome and Firefox. In query 4, leave the Chrome and Firefox lists as placeholders. If a Chrome or Firefox row shows up as **Policy**, that browser's block-all policy is missing or broken.

Firefox extension IDs are email-style (like `jid1-...@jetpack`) or a GUID in braces, not 32-character store IDs.

## Detection rule

You can turn query 3 into a custom detection rule that alerts when it returns rows. If you do, add `DeviceId` to the `project` line. These extension tables don't have `ReportId`, so test the rule before you trust it.

## Good to know

- Windows only.
- The tables are a current snapshot with no history, and entries expire after 7 days without a refresh.
- If device names come back blank, widen the time range to seven days.
