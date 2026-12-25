# AbrDrive for Outlook

AbrDrive for Microsoft Outlook saves a received attachment from Outlook to a folder on your AbrDrive server, and puts share links to your AbrDrive files and folders in the messages you write.

Requires an AbrDrive server, licensed separately. This plugin runs against your own server and your own account; nothing passes through AbrDrive's servers.

## Status

First supported AbrDrive version: 2026.10.13. Tested in Outlook on the web (Firefox) with an Outlook.com personal account: sign-in, Save to AbrDrive and Attach from AbrDrive. Not yet tested with Microsoft 365 work or school accounts or in the desktop Outlook apps.

## What it does

- **Save to AbrDrive**: open a received message, pick one of its attachments and a folder on your server, and save. The plugin uploads the attachment through the server's normal upload route, so the server's scanning, type checks and size limits apply.
- **Attach from AbrDrive**: while writing a message, pick a file or folder on your server, set when the link expires (30 days unless you change it) and, if you want, a password, and insert the link. The plugin creates a download-only share through the server's share route and puts the link the server returns at the cursor, or at the top of the message when the cursor is not in the body. A folder shared with anyone who has the link needs a password. By default the share is for the people on the mail only (To, Cc and Bcc): each recipient opens it by signing in to your AbrDrive server with an account on that email address, or by registering one first. You can choose Anyone with the link instead; then anyone who has the link can download what you share, and the task pane warns you above the button. The server's own sharing rules apply as they are, including how many people one share may have and the notices AbrDrive itself sends. While the task pane stays open, a people share follows the mail: people you add to or remove from To, Cc or Bcc are added to or removed from the share. The password is not put in the message: send it to the recipients another way. No file is copied into the message.

## What it reads

When the task pane opens, the plugin reads the names, sizes and types of the open message's attachments to list them. When you save, it reads the attachment you picked and sends it to your own AbrDrive server. While you write a message, it reads the body's format (HTML or plain text) and inserts the link at the cursor. It then reads the body once, inside the task pane only, to check that the link is there, and puts the link at the top of the message if it is not. The body's text is not sent anywhere and is not kept. For a share with the people on the mail, it reads the addresses in To, Cc and Bcc and sends them to your own AbrDrive server, again whenever they change while the task pane is open. It sends nothing to AbrDrive's own servers. Outlook itself is Microsoft's product and works under Microsoft's own terms.

## Requirements

- An AbrDrive server that serves this plugin's pages, reachable from the user's browser.
- An AbrDrive account on that server.
- A Microsoft 365 administrator who can upload an add-in manifest, or a user who can upload a custom add-in.
- An Outlook client that supports Mailbox requirement set 1.8.

## Install

From AbrDrive 2026.10.13, the AbrDrive installer (`install.sh`) asks "AbrDrive for Outlook" on a server that runs the AbrDrive web app. Answering Yes does three things:

1. It serves the plugin pages (the files in `src/`) under `/outlook/` on the web app's address.
2. It creates the sign-in entry for the plugin on the AbrDrive server (see below).
3. It writes the manifest, filled with that server's addresses, and serves it at `<web app address>/outlook/manifest.xml`. The same file is in the install folder as `abrdrive-outlook-manifest.xml`.

Your Microsoft 365 administrator then downloads the manifest from that address and installs it in the Microsoft 365 admin center (Integrated apps) and assigns it to users. A single user can install it for their own mailbox instead, by custom add-in upload.

Answering No on a later run of the installer stops serving the pages and removes the sign-in entry, which signs out everyone who signed in through the plugin. The pages folder and the manifest file stay on the server. Answering Yes again brings it back; the manifest already installed in Microsoft 365 keeps working.

Version 1.1 of the manifest adds the Attach from AbrDrive button and asks for read and write access to the message being written (ReadWriteItem instead of ReadItem), which inserting a link needs. An administrator who uploaded version 1.0 must upload the new manifest again; until then users keep Save to AbrDrive only.

The server address is not built into the plugin. The pages read it from the server's own configuration file (`/assets/config.json`), the same file the AbrDrive web app uses. They also read the upload terms' wording from the web app's translation files (`/assets/i18n/<language>.json`), so the link words read exactly as in the web app; without those files nothing is saved while the terms are on.

## Sign-in

The plugin signs you in to your own AbrDrive server with your normal account, in a sign-in window opened by Outlook. The first time, the server asks you to allow access for "AbrDrive for Outlook". The plugin keeps its access and refresh tokens in the task pane's session storage, which the browser clears when the pane's session ends, and stores nothing in your mailbox or Outlook settings. Sign out from the task pane; if you sign in again in the same pane, the server asks for your password again.

## Limits

- Files larger than your account's upload limit cannot be saved; the server decides the limit.
- One attachment per save.
- Cloud attachments, and attached messages or events, are not supported.
- Outlook mobile and Exchange Server on-premises are not supported: the buttons need a newer add-in interface (Mailbox 1.8) than those offer.
- One file or folder per link. Folder links are download only.
- Changes to To, Cc and Bcc made while the task pane is closed are not followed. If you add someone after closing it, open AbrDrive for Outlook again before sending.
- If the server refuses a recipient (for example a name it cannot read as an email address), the plugin names it and inserts nothing. Distribution lists and groups are passed on as Outlook gives them; the server decides.
- If your AbrDrive server cannot return share links yet, Attach from AbrDrive inserts nothing and says so. The share it created stays under Shares in AbrDrive, where you can turn it off.
- If your account is set to show upload terms before each upload, the plugin shows a box to tick above Save, with links to the terms, for each save. Nothing is uploaded until you tick it.

## Configuration for administrators

The AbrDrive server needs a client entry for the plugin in its Identity configuration (`ClientConfigs/Clients_<environment>.json`): client id `abrdrive-outlook`, a public client with explicit consent and PKCE, the redirect address `<App address>/outlook/callback.html`, the authorization code and refresh token grants, and the `api` scope. The AbrDrive installer writes this entry when you answer Yes to "AbrDrive for Outlook" (see Install), and removes it when you answer No on a later run.

## Development

The pages are plain HTML and JavaScript modules with no build step. Run the unit tests with `npm test` (Node.js 20 or later).

## Reporting a security problem

Please do not open a public issue for a security problem. Write to hello@abrdrive.com with "security" in the subject. See SECURITY.md.

## Licence

This plugin is released under the MIT licence (see `LICENSE`). It comes with no warranty: you use it at your own risk. It contains no part of the AbrDrive server and gives no right to use it. AbrDrive is commercial software under its own [Terms and Conditions](https://www.abrdrive.com/en/terms); its [Disclaimer](https://www.abrdrive.com/en/disclaimer) and [Privacy Policy](https://www.abrdrive.com/en/privacy) apply to your AbrDrive server. The AbrDrive name and logo are not covered by the MIT licence. Microsoft, Microsoft 365 and Outlook are trademarks of the Microsoft group of companies. AbrDrive is not affiliated with, endorsed by or sponsored by Microsoft.

## Changelog

See CHANGELOG.md.
