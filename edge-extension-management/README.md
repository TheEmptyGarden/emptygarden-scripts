# Edge extension management

Blog post: [Edge Extensions: The Setting That Lies](https://emptygarden.info/edge-extensions-the-setting-that-lies/)

Two versions of the Edge `ExtensionSettings` policy from my lab. Use one policy, in one tool (EMS or Intune), for extensions.

| File | `"*"` default | What it does |
| --- | --- | --- |
| [extensionsettings-lockdown-blocked.json](extensionsettings-lockdown-blocked.json) | `blocked` | Blocks every extension that isn't listed. Already-installed ones are disabled, not uninstalled. |
| [extensionsettings-lockdown-removed.json](extensionsettings-lockdown-removed.json) | `removed` | Uninstalls every extension that isn't listed, on every device the policy reaches. |

Start with `blocked`. Once your allow list is solid and piloted, switch to `removed`. Make sure your allow list is complete first, because anything you forgot disappears from your users' browsers.

## The extensions in these files

These are my lab's test extensions. Swap in your own.

- `oplgganppgjhpihgciiifejplnnpodak` Graph X-Ray (Edge Add-ons), allowed
- `hlepfoohegkhhmjieoechaddaejaokhf` Refined GitHub (Chrome Web Store), allowed
- `mfbcdcnpokpoajjciilocoachedjkima` iCloud Passwords (Edge Add-ons), force-installed
- `eimadpbcbfnmbkopoojfekhnkhdbieeh` Dark Reader (Chrome Web Store), force-installed

## Other settings from the post

- Set `BlockExternalExtensions` to `true`. CIS L1 recommends it. It blocks extensions installed from outside a store, not the Edge Add-ons or Chrome Web Store.
- In EMS, the **Unmanaged extensions** dropdown only offers allow all or block all. To get `removed`, export the policy, change the `"*"` entry's `installation_mode` to `removed`, and import it back.

Related: [Edge Extensions: The Button That Breaks Everything](https://emptygarden.info/edge-management-service-extensions/)
