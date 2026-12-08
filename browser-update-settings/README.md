# Browser update settings

Blog posts: [Aggressive Browser Updates with Intune: Edge, Chrome, and Firefox](https://emptygarden.info/aggressive-browser-updates-with-intune-edge-chrome-and-firefox-plus-rollback-because-youll-need-it) and [Edge Management Service Monitoring](https://emptygarden.info/edge-management-service-monitoring/)

| File | What it is |
| --- | --- |
| [relaunchwindow-overnight.json](relaunchwindow-overnight.json) | The `RelaunchWindow` value for Edge and Chrome: 02:00 for 240 minutes, so 02:00 to 06:00 local time. |

Paste it as the value of `RelaunchWindow` in an Intune Settings catalog profile. `RelaunchWindow` doesn't force a restart by itself. It moves the end of the notification period into the window you set, so a forced relaunch happens overnight instead of in the middle of a Teams call.

## Recommended enterprise values from the posts

| | Edge | Chrome | Firefox |
| --- | --- | --- | --- |
| Updates | Update policy override: Always allow or Automatic silent only | Update policy override: Always allow or Automatic silent (CIS L1 recommends this) | `AppAutoUpdate` Enabled, `DisableAppUpdate` Disabled (CIS L1) |
| Relaunch prompt | `RelaunchNotification` Required (CIS L1 recommends this) | `RelaunchNotification` Required (CIS L1 recommends this) | No policy exists |
| Relaunch deadline | `RelaunchNotificationPeriod` 86400000 (24 hours, CIS L1 recommends this) | `RelaunchNotificationPeriod` 86400000 (CIS L1 recommends this) | No policy exists |
| Stragglers | `RelaunchFastIfOutdated` 7 | `RelaunchFastIfOutdated` 7 | n/a |
| Restart window | `RelaunchWindow` overnight | `RelaunchWindow` overnight | n/a |
