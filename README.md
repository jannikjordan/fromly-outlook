# Fromly for Outlook

Classic Outlook has no setting to make a shared mailbox the default From address. Every new mail starts with your own account, and you have to change From by hand each time.

Fromly is an add-in for Classic Outlook. You choose a sender once, and every new mail window opens with that sender in the From field. You can still pick a different sender in a single mail. Each sender can also bring its own signature, which follows when you change From.

## Requirements

- Classic Outlook for Windows: Outlook 2021, Outlook 2024 or Microsoft 365 Apps, 32-bit or 64-bit.
- Not supported: New Outlook, Outlook for Mac and Outlook on the web. Those versions have no add-in API that can change the sender of a new mail.

## Screenshots

The "Default sender" button on the Options tab of a new mail:

![Default sender button on the Options tab](docs/images/ribbon-button.png)

The settings dialog:

![Settings dialog](docs/images/settings.png)

A new mail with the chosen sender already in the From field:

![New mail with the chosen sender in From](docs/images/from-field.png)

## Quick install

1. Download `Fromly-Setup-<version>.exe` from the Releases page of this repository.
2. Close Outlook.
3. Run the file. It installs for your user only and needs no administrator rights.
4. Windows SmartScreen may warn that the file is from an unknown publisher, because the installer is not code-signed. Click "More info", then "Run anyway".
5. Start Outlook.

More detail, including a manual install for administrators, is in [docs/installation.md](docs/installation.md).

## How to use

1. In Outlook, click New Email.
2. Open the Options tab. The "Default sender" button is next to the Show Fields group (Bcc, From).
3. Click "Default sender" and pick a sender from the list. The list contains your accounts, shared mailboxes that Outlook has opened, and addresses you added yourself.
4. Click Save.

From then on, new mails start with that sender. Choose "None (Outlook default)" to turn the feature off.

The checkbox "Also apply to replies and forwards" is off by default. When it is off, replies and forwards keep the sender Outlook picks. A mail that already has another sender, for example a draft you reopen, is left alone.

### Signatures per sender

Each address in the dialog has two signature lists: one for new mails and one for replies and forwards. They offer the signatures you created in Outlook (File > Options > Mail > Signatures), "No signature", and "Outlook default", which keeps what Outlook would insert.

- A new mail that starts with a mapped sender gets that sender's signature.
- When you change From in a mail, the signature changes with it, also in inline replies and with "Other Email Address". Switching back to an address without a mapping brings back the signature Outlook uses for that account.
- If you edit the signature text in a mail, Fromly stops changing that mail's signature. Outlook itself may still replace it when you change the account.
- Turn off "Switch the signature when From changes" to keep only the signature a mail opens with.

Signatures are read from your local signatures folder. Signatures stored only in the cloud (roaming signatures without a local copy) and mails in Rich Text format are left as Outlook made them.

The choice is stored per Outlook profile.

## Supported languages

| Language   | Code |
|------------|------|
| English    | en   |
| German     | de   |
| Swedish    | sv   |
| Danish     | da   |
| French     | fr   |
| Italian    | it   |
| Czech      | cs   |
| Polish     | pl   |
| Spanish    | es   |
| Portuguese | pt   |

Fromly follows Outlook's display language and falls back to English when there is no translation.

## Shared mailboxes and permissions

To send as a shared mailbox you need the Send As or Send on Behalf permission on that mailbox. Without one of them, Exchange rejects the mail when you send it.

- With Send As, recipients see only the shared mailbox.
- With Send on Behalf, recipients see "Your Name on behalf of Shared Mailbox".
- Where the sent mail is saved depends on the Exchange settings of the mailbox. Administrators can change this with the mailbox settings `MessageCopyForSentAsEnabled` (Send As) and `MessageCopyForSendOnBehalfEnabled` (Send on Behalf).

## Uninstall

Open Windows Settings, go to Apps, select "Fromly for Outlook" and click Uninstall. Close Outlook first. The uninstaller asks whether to delete your settings, log and diagnostics reports too (`%APPDATA%\Fromly` and `%LOCALAPPDATA%\Fromly`); a silent uninstall keeps them.

## Documentation

- [Installation guide](docs/installation.md): installer, manual install, troubleshooting.
- [Architecture](docs/architecture.md): how the add-in works, for developers.

## Building from source

You need the .NET SDK version from `global.json`. The tests and the installer build run on Windows only.

```
dotnet build Fromly.sln -c Release
dotnet test
```

The add-in targets .NET Framework 4.8. The installer needs Inno Setup 6 and is built with `scripts/installer/Build-Installer.ps1`.

## Contributing

Open pull requests against `dev`, not `main`. CI builds and tests every pull request and links a test installer in it.

## Releases

Work lands on `dev` first; `main` only changes through a release PR the maintainer approves:

- Pull requests target `dev`. Dependabot's weekly update PRs, and the maintainer's PRs with the `automerge` label, merge themselves once the `ci-ok` check is green.
- While `dev` is ahead of `main`, CI keeps one open PR "Release: dev to main". Approving it merges it as soon as `ci-ok` is green on the approved commit. Dependabot security fixes go straight to `main` and are approved the same way.
- Each merge to `main` creates a draft release named `vYYYY.MM.N` (year, month, running number). The release notes are generated from the commit messages since the last published release. The maintainer reviews and publishes the draft; publishing creates the tag, and only the newest draft is kept.
- Every release file carries a build provenance attestation. Check a download with `gh attestation verify Fromly-Setup-vYYYY.MM.N.exe -R jannikjordan/fromly-outlook`, or compare it with `SHA256SUMS.txt`.

Each pull request from this repository, the release PR included, gets one comment with a link to `Fromly-Setup-dev.exe` from its latest build, for testing before the merge. CI keeps only that build: a new push deletes the artifacts of the older runs, and closing or merging the pull request deletes all of them. Pull request artifacts expire after 7 days, the artifact of a `main` build after 1 day (its files are kept in the draft release). A daily job deletes any test installer no open PR needs.
