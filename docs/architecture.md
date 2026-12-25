# Architecture

This page explains how Fromly for Outlook works. It is written for developers who change the code.

## Why a COM add-in

Classic Outlook can only change the sender of a new mail from inside the Outlook process. The web add-in model (Office.js) exposes `Office.context.mailbox.item.from` as read-only in compose mode, and Outlook on the web and New Outlook offer no other hook. So Fromly is a COM add-in written in C# for .NET Framework 4.8, and it works in Classic Outlook for Windows only.

The add-in uses the Outlook object model: `Application.Inspectors`, `Explorers`, `MailItem.SendUsingAccount` and `MailItem.SentOnBehalfOfName`. The Outlook primary interop assembly is referenced at compile time with its types embedded, so nothing of it ships.

## How Outlook loads the add-in

Outlook reads add-in registrations from the registry at startup. Fromly registers for the current user, so no administrator rights are needed.

| Key | Purpose |
|-----|---------|
| `HKCU\Software\Microsoft\Office\Outlook\Addins\Fromly.Connect` | Tells Outlook the add-in exists. Values: `FriendlyName`, `Description`, `LoadBehavior` = 3 (load at startup). |
| `Software\Classes\Fromly.Connect` | ProgID, points to the CLSID. |
| `Software\Classes\CLSID\{DA7AF085-808F-4F67-A2E9-26DB9DD36609}` | COM class. |
| `...\InprocServer32` | Server is `mscoree.dll`, which hosts the CLR. Values `Class`, `Assembly`, `RuntimeVersion` (v4.0.30319) and `CodeBase` (file URI of `Fromly.dll`) tell the CLR what to load. |

The class keys are written to both the 64-bit and the 32-bit registry view, because 32-bit and 64-bit Outlook read different views. The class is also marked with the managed-class implemented category, as `regasm` does.

The entry point is `Connect` (ProgID `Fromly.Connect`). It implements two interfaces, declared in `src/Fromly/Interop/OfficeInterfaces.cs`:

- `IDTExtensibility2`, the add-in lifecycle: `OnConnection`, `OnStartupComplete`, `OnBeginShutdown`, `OnDisconnection`, `OnAddInsUpdate`.
- `IRibbonExtensibility`, which supplies the ribbon XML through `GetCustomUI`.

`OnConnection` reads Outlook's display language and logs the version. `OnStartupComplete` starts the work. When a user enables the add-in from the add-ins dialog while Outlook is running, `OnStartupComplete` does not fire, so `OnConnection` starts directly if the connect mode is `AfterStartup`. Startup only wires events. Mailbox discovery waits until the settings dialog opens, so Outlook starts fast. Every entry point catches and logs exceptions, because an exception escaping into Outlook can get the add-in disabled.

## Ribbon

`GetCustomUI` returns `UI/Ribbon.xml` (an embedded resource) only for the ribbon id `Microsoft.Outlook.Mail.Compose`, the window of a new mail. For every other id it returns null.

The XML adds one group, "Default sender", to `TabOptions`, with `insertAfterMso="GroupFields"` (the built-in group with Bcc and From). Office does not allow custom controls inside a built-in group, so the add-in has its own group right behind it. The group holds one large button. The labels and the supertip come from `GetLabel` and `GetSupertip`, which read the language pack. `onAction` calls `OnOpenSettings`, which opens `SettingsForm` as a child of Outlook's active window.

Callbacks are bound by name through IDispatch, so the class uses `ClassInterfaceType.AutoDispatch`.

## Compose flow

```mermaid
flowchart TD
    A[New mail window opens] --> B[NewInspector event]
    C[Inline reply or forward] --> D[Explorer InlineResponse event]
    B --> E[Describe the item]
    D --> E
    E --> F{SenderPolicy.Decide}
    F -->|Skip| G[Leave the item alone]
    F -->|UseAccount| H[Set SendUsingAccount]
    F -->|UseOnBehalf| I[Set SentOnBehalfOfName]
    B -.->|item not ready yet| J[Retry once on Activate]
    J --> E
```

`ComposeWatcher` subscribes to `Inspectors.NewInspector` and to `InlineResponse` on every explorer (the main windows, including ones opened later). The sender is applied inside `NewInspector`, which fires before the window shows. Only the first compose window after Outlook starts shows that value in the From field. Later windows keep showing the account, although `SentOnBehalfOfName` and `SendUsingAccount` hold the new values. Changing `SentOnBehalfOfName` after the window is drawn does not refresh the field either, but assigning `SendUsingAccount`, even to the account it already has, does. So after applying a sender the watcher hooks the inspector's `Activate` event once and assigns the item's account again (`OutlookProfile.RedrawFrom`). This was tested on Microsoft 365 Apps 16.0.20625 with three new mails in a row. If the item cannot be read in `NewInspector`, the watcher applies the sender on the first `Activate` instead.

Inline replies have no inspector. `InlineResponse` fires with the new item, and the watcher treats it as a reply or forward.

COM objects that have event handlers are kept in fields. A garbage-collected wrapper stops firing events.

### Decision rules

`SenderPolicy.Decide` is a pure function with no Outlook calls, so it is unit tested. It checks these rules in order. The first match returns `Skip`.

| Rule | Result |
|------|--------|
| No default sender is set | Skip |
| The item is not a mail item | Skip |
| The item is not new (sent, or already saved, so it has an EntryID) | Skip |
| It is a reply or forward and the option is off | Skip |
| `SentOnBehalfOfName` is already set | Skip |
| `SendUsingAccount` is set and is not the profile's default account | Skip |
| The default sender is already the current account, or no account is set and the sender is the default account | Skip |
| The default sender is an account in the profile | UseAccount |
| Otherwise | UseOnBehalf |

`OutlookProfile.Describe` fills the input. A reply or forward is recognized by `ConversationIndex`: a new conversation has a 22-byte index (44 hex characters), and a reply or forward adds at least one 5-byte block. An inline response passes the answer in directly. The profile's default account is the account whose delivery store is the default store.

## Sender types

- `UseAccount`: the sender is an account in the profile (`Session.Accounts`). `MailItem.SendUsingAccount` is set to it.
- `UseOnBehalf`: the sender is not an account. This covers shared mailboxes and manually added addresses. The add-in sets `SentOnBehalfOfName` to the address. It also sets `SendUsingAccount` to the Exchange account the mail goes through (`SenderPolicy.TransportAccount`): the only Exchange account, else the only one on the mailbox's domain, else the item's current account if it is one of them. If none of these fits, for example with several organizations in one profile, the add-in sets nothing and logs "not applied", because a guess could send through another organization. A profile without Exchange keeps the item's account. Whether recipients see "on behalf of" or only the shared mailbox depends on the permission (Send As or Send on Behalf) that Exchange grants.

## Finding shared mailboxes

`OutlookProfile.Discover` runs when the dialog opens. It lists:

1. Every account in the profile (kind Account).
2. Every store in `Session.Stores` whose `ExchangeStoreType` is `olExchangeMailbox` or `olAdditionalExchangeMailbox`, except the delivery stores of accounts already listed (kind Shared). These are the automapped and manually added mailboxes.
3. Addresses the user typed in "Add address" (kind Manual, stored in the settings).

A shared store has no SMTP address of its own. The code reads `PR_MAILBOX_OWNER_ENTRYID` (`0x661B0102`) from the store's `PropertyAccessor`, resolves the entry with `Session.GetAddressEntryFromID`, and takes `GetExchangeUser().PrimarySmtpAddress`. If that fails, the store is listed with its display name, marked "Address not found", and cannot be selected. A failing store is logged and skipped, so one broken mailbox does not empty the list.

If the saved sender is no longer in the list, the dialog shows it disabled with the tag "Not found in profile". The setting itself stays, and the policy still applies it.

## Diagnostics

The Diagnostics button in the dialog runs `DiagnosticsReport`. It writes a text file next to the log with:

1. Outlook version, profile, connection mode, default store and current user.
2. Every account: type and, for Exchange accounts only, connection mode, delivery store and the `AlternateMailboxes` list from `Account.AutoDiscoverXml` (the mailboxes Exchange automaps for the user). `DeliveryStore` is not read for other account types, because it opens their data file.
3. Every store, read by index: `DisplayName`, `FilePath`, `IsDataFileStore`, the readable strings inside `StoreID`, then `ExchangeStoreType`. Only stores of a mailbox type (`olPrimaryExchangeMailbox`, `olExchangeMailbox`, `olAdditionalExchangeMailbox`) get `IsCachedExchange` and the `PropertyAccessor` reads: `PR_MAILBOX_OWNER_NAME`, `PR_MAILBOX_OWNER_ENTRYID` and the resolved owner.
4. Every value under `HKCU\Software\Microsoft\Office\<version>\Outlook\Profiles\<profile>` that contains an email address (strings, and text runs in binary values), with its key and value name. Outlook does not document where it keeps the addresses typed in the From field ("Other email address"), so this shows where they are. It only reads.
5. The result of `Discover`, run last because it reads `DeliveryStore` of every account.

The button offers the report in two forms. The anonymized one passes every value through `Anonymizer` (pure, unit tested): display names become `nameN`, addresses `userN@domainN.example` (one placeholder per address and per domain), non-public host names `domainN.example`, paths keep only their root and extension, and the Windows user folder becomes `user`. A name or path seen once is also replaced wherever it shows up later, for example in an error message or in the strings of an entry ID. Public Microsoft hosts stay, since they only show which service a store uses.

Every value is read on its own, and an error is written in its place, with the HRESULT for COM errors. Each line is appended to the file at once, so if a call shows an Outlook dialog or hangs, the file ends at that call. The parsers (`MailboxHints`: hex decoding, string runs in entry IDs, autodiscover XML) are pure and unit tested.

`ComposeWatcher` logs every decision with the rule from `SenderPolicy.Decide(..., out reason)`. After it sets a sender it logs `SendUsingAccount` and `SentOnBehalfOfName` right away and again after the redraw on the inspector's first `Activate`, to show whether Outlook kept the values.

## Signatures

Outlook marks the signature in a compose item with the hidden Word bookmark `_MailAutoSig`. `SignatureTracker` watches every new compose item (inspector or inline response) while at least one address has a signature mapping, and `SignatureSwapper` replaces only that bookmark's range. Word is late bound through `Inspector.WordEditor` or `Explorer.ActiveInlineResponseWordEditor`.

```mermaid
flowchart TD
    A[Compose item tracked] --> B{Bookmark within 2 s?}
    B -->|yes| C[Fingerprint signature, apply mapping of the opening sender]
    B -->|no| D{Opening sender mapped to a signature?}
    D -->|yes| E[Insert at Outlook's spot: start of the third paragraph]
    D -->|no| F[Leave the item alone]
    C --> G[PropertyChange SendUsingAccount or SentOnBehalfOfName]
    E --> G
    G --> H{Signature still matches the fingerprint?}
    H -->|no| F
    H -->|yes| I[Wait 300 ms for Outlook's own swap, then apply mapping]
    I --> G
```

Rules (`Signature.OnOpen`, `Signature.OnChange`, pure and unit tested):

- Each address maps to a choice for new mails and one for replies and forwards: a signature name, "No signature" (`<none>`), or nothing, which means Outlook's own choice.
- On open, only a mapped sender changes the signature.
- On a From change between two unmapped senders, Fromly does nothing; Outlook swaps between account signatures by itself. When either sender is mapped, the new sender's mapping applies, and an unmapped sender gets the signature Outlook assigns to its account (`New Signature` and `Reply-Forward Signature` under the profile's account keys in the registry, read by `SignatureStore.OutlookDefault`). If that signature is unknown, for example a roaming signature without a local file, the item is left as it is.

Behaviour of Outlook this relies on, tested on Microsoft 365 Apps 16.0.20625:

- Outlook does not change the signature when code sets the sender, so the add-in does it.
- On a manual From change, `MailItem.PropertyChange` fires for `SendUsingAccount` and then `SentOnBehalfOfName`, also in inline replies and for "Other Email Address". Outlook then swaps the signature between account signatures itself, and removes it together with the bookmark when the new account has none. The tracker therefore checks for user edits inside the first event, remembers where the signature started, and swaps 300 ms later, after Outlook.
- The signature HTML is rendered in a hidden helper mail item, and its `WordEditor.Content.FormattedText` is copied into the bookmark range; the bookmark is set again on the result. `Range.InsertFile` adds the file as an attachment instead, and `Documents.Open` and `Documents.Add` are not available in Outlook's editor. Word in the helper item does not load `file:` pictures, so pictures from the signature folder are attached to the helper with a content ID (`PR_ATTACH_CONTENT_ID`) and the HTML points at `cid:`. The sent mail carries them as embedded pictures. Other local or network picture paths are dropped, and so are local or network paths in links, backgrounds and a `<base>` tag (`SignatureHtml.Sanitize`, a small tokenizer that reads real tags and attributes, also inside Office conditional comments). CSS in style attributes (HTML-decoded) and style elements goes through a token scanner (`SignatureHtml.CleanCss`): comments are dropped, strings copied, and names and url values read with their CSS escapes undone per token. A url stays only if it is a web, `data:` or `cid:` url, otherwise it becomes `none`; `@import` and the functions `expression`, `image` and `image-set` drop the whole CSS. Outlook would not send such references, and opening a network path can send Windows credentials. Web pictures stay links.
- Plain text mails take the `.txt` file through `Range.Text`. Rich Text mails have no bookmark and are skipped.

Safety:

- User edits win. A signature the user deleted (its bookmark gone before Outlook's swap) is not put back. The tracker keeps a fingerprint of the signature (`Signature.Fingerprint`: SHA-256 of the range's `WordOpenXML` body without the ids Word renews on every read and the proofing marks it adds while the user types, plus link targets and picture data). If the signature changed since Fromly last saw it, the item is left alone.
- Each swap is one custom undo record ("Fromly signature"). If it fails half way and the body changed, that record is undone. A swap is skipped while another custom undo record is open.
- Files are read only from `%APPDATA%\Microsoft\<signatures folder>` (the name Outlook records in `Common\General\Signatures`): signature names must be plain file names, every folder on the way must be a real directory (no reparse point), and files are size-limited (1 MB for signatures, 4 MB per picture, 20 pictures).
- A swap still waiting when the user clicks Send runs before the mail goes. `Close` only ends the watch once the item is really gone, since the "save changes?" prompt can cancel it.
- The helper item raises `NewInspector`; `ComposeWatcher` ignores it while `SignatureSwapper.InHelper` is set.

Limits: a signature edit made in the 300 ms between picking a new From and the swap is not seen (the swap is one undo step); the signatures folder is trusted as far as `%APPDATA%` (a redirected `%APPDATA%` is read like Outlook reads it); an item that opens without a signature and without a sender mapped to one is never changed, also after a later From change (where to put a signature into text the user already wrote is a guess); edits made to the signature before a switch between two unmapped senders are Outlook's to handle; after "No signature" and a later insert, one extra empty line can remain above the signature.

## Settings

`SettingsStore` reads and writes `%APPDATA%\Fromly\settings.json`. The file holds a `profiles` object keyed by Outlook profile name (case-insensitive), so two profiles keep separate choices. Each profile has `defaultSender`, `applyToRepliesAndForwards`, `manualAddresses`, `signatures` (address to `newMail` and `reply`) and `switchSignatures` (missing means on). Loading drops signature entries whose address or name is not valid.

Saving writes a temporary file and replaces the original, so a crash cannot leave half a file. A missing or unreadable file yields defaults and a log entry. The log is `%LOCALAPPDATA%\Fromly\addin.log`, with one rotated copy after 1 MB.

## Language packs

Packs are the JSON files in `src/Fromly/lang/` (flat key to text maps). The project embeds them as resources named `Fromly.lang.<code>.json`, so adding a language means adding a file.

`Localizer.For` takes a list of cultures in order of preference. `Connect` passes Outlook's UI language (`Application.LanguageSettings.LanguageID(msoLanguageIDUI)`, read late bound) first, then the process UI culture. For each culture the localizer tries the full name (for example `de-at`), then the two-letter code (`de`). The first one with an embedded pack wins. If none matches, the language is English.

English is the reference pack. A key that is missing in the chosen pack falls back to the English text, and a key missing in both shows the key itself.

## Installer and registration

All registry work lives in `scripts/Install.ps1`. The Inno Setup installer (`scripts/installer/Fromly.iss`) does not duplicate it. It copies `Fromly.dll` and `Install.ps1` to `%LOCALAPPDATA%\Programs\Fromly` (per-user setup, `PrivilegesRequired=lowest`) and runs `Install.ps1 register` after the files are in place. Uninstall runs `Install.ps1 unregister`; a `[Registry]` section with `uninsdeletekey` removes the same keys again in case that step fails. An interactive uninstall then asks whether to delete `%APPDATA%\Fromly` and `%LOCALAPPDATA%\Fromly` (settings, log, reports); a silent one keeps them. The wizard refuses to continue while `OUTLOOK.EXE` is running. `AppId` must never change, because upgrades and the uninstall entry depend on it.

For admins, `Install.ps1 install` copies the DLL itself and then registers it. `--machine` writes only the COM class keys, under HKLM instead of HKCU (see CI). It refuses to run unless `CI=true`, because a machine-wide class must not point at a DLL in a folder one user can change. The Outlook add-in key is per user and never touched by `--machine`. `--dry-run` prints the steps.

## CI

`.github/workflows/build.yml` runs on pull requests, on pushes to `main`, and when another workflow dispatches it for `dev` or `main`. On a Windows runner it:

1. Installs the pinned Inno Setup (version and SHA-256 in the workflow), checks that the .NET SDK matches `global.json`, fails on NuGet packages with known vulnerabilities, then restores, builds (Release, with the version from the release tag) and runs the unit tests.
2. Builds the native load host in x64 and x86 (`tests/LoadHost`).
3. Builds the installer.
4. Installs it silently, loads the add-in with the load host, then uninstalls it (`scripts/installer/Test-Installer.ps1`), checking the registry and files at each step.
5. Packages the zip, the DLL, the installer and `SHA256SUMS.txt`.

The load host (`loadhost.cpp`) imitates Outlook's COM calls without Outlook: `CLSIDFromProgID`, `CoCreateInstance` in process, `QueryInterface` for `IRibbonExtensibility`, then `OnConnection`, `OnStartupComplete`, `GetCustomUI`, `OnBeginShutdown`, `OnDisconnection`. It checks that the returned ribbon XML parses and has the root `customUI`. It is built for both x64 and x86, because each bitness reads a different registry view. It passes a dummy application object that is not an Outlook `Application`, so `OnConnection` fails on purpose and logs "OnConnection failed". The test checks that log line to prove the add-in code ran. The same run fails if a COM interface has methods in the wrong order, which is the mistake it was written to catch.

The CI runner is elevated, and COM ignores per-user class registrations for an elevated process. So during the load test the workflow runs `Install.ps1 register --machine`, which writes the class keys under HKLM and points them at the DLL the installer placed. It runs `unregister --machine` afterwards.

`ci-ok` is the one check the branch rules require: it is green only when the build job passed. Its other jobs:

- `pr-build` posts the test installer link on the PR and deletes older builds' artifacts (`scripts/ci/Update-PrBuild.ps1`). It always runs `main`'s copy of the script, so a PR cannot change what runs with these permissions.
- `auto-merge` squash-merges a PR into `dev` once `ci-ok` is green, for Dependabot PRs and for the owner's PRs with the `automerge` label, with `--match-head-commit` so a later push is never merged unseen. It then calls `promote.yml`.

Other workflows:

- `promote.yml` keeps one open PR from `dev` to `main` and starts a build on `dev` when no pull request event will, because a PR or merge made with `GITHUB_TOKEN` starts no workflows.
- `merge-main.yml` runs when a review is submitted. Only the owner's approval of the PR's current head commit counts. It waits for `ci-ok` on that commit, merges, starts the `main` build, cleans up the PR's installers and merges `main` back into `dev`. On failure it comments on the PR.
- `security.yml` runs CodeQL (C# and the workflows) on PRs and pushes to `main`, and daily together with a NuGet advisory check of `main`.
- `pr-closed.yml` deletes a closed PR's test installers. It is separate from `build.yml` so a closed PR never leaves a skipped `ci-ok` behind, which GitHub would count as passed.
- `cleanup.yml` deletes test installers daily that no open PR needs any more.

The scripts these jobs run live in `scripts/ci` and are always taken from `main`: `Update-PrBuild.ps1` (installer comment and artifact cleanup), `Remove-MergedBranch.ps1` (deletes a merged branch only while it still points at the merged commit), `Find-ReleasePr.ps1` and `Test-VulnerablePackages.ps1` (also fails when the advisory data cannot be read).
- `.github/dependabot.yml`: weekly version updates into `dev`, grouped per ecosystem (GitHub Actions, NuGet, .NET SDK). Security updates always target `main`.

Branch rules: `main` needs a PR with the code owner's approval and a green `ci-ok`, no force pushes, no deletion. `dev` allows no force pushes or deletion. Third-party actions are pinned to a commit SHA.

## Release flow

On a push to `main` (or a dispatch by `merge-main.yml`):

1. The `version` job collects existing git tags and release tags (drafts included) and runs `scripts/release/Get-NextVersion.ps1`. The result is `vYYYY.MM.N`: the current UTC year and month, and one more than the highest N already used in that month (1 if there is none).
2. The `build` job builds with that version and runs all the checks above. Pull requests build as `dev` with version 0.0.0.
3. The `release` job attests the build outputs (`actions/attest`), runs `scripts/release/New-Changelog.ps1` and creates a draft GitHub release with all of them attached.

The changelog covers the commits (merge commits excluded) since the last published release, so drafts that were never published are included. Conventional commit prefixes pick the heading: `feat` goes under Features, `fix` under Fixes, everything else under Other. Publishing the draft creates the tag.

Runs for `main` are queued and never cancelled, so each push gets its own version number.
