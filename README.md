# Outgoing Font Enforcer for Outlook

A sideloaded Outlook add-in for new Outlook / Outlook on the web. It automatically enforces a user-selected target font when a message is sent.

## Intended behavior

- Default target font: **Calibri**.
- The target font is selected in the add-in task pane. The field is an editable dropdown, so you can pick a common font or type another font name.
- New messages: applies the target font to the outgoing message body.
- Replies: in new Outlook conversation mode, uses Outlook's current-reply isolation and does not rewrite quoted history.
- Forwards: uses a CSS-only, fail-safe path and never rewrites the forwarded history.
- Hebrew and non-Hebrew text are treated identically.
- If the add-in cannot safely isolate the newly-authored content, it blocks Send rather than modifying historical content or images.

## GitHub Pages URL

This project is preconfigured for:

`https://shimonamir81.github.io/outlook-font-enforcer/`

If the repository name changes, update every URL in `manifest.xml`.

## Publish on GitHub Pages

1. Create a repository named `outlook-font-enforcer` in the `shimonamir81` GitHub account.
2. Upload all files from this project to the repository root, preserving the `assets`, `commands`, and `taskpane` folders.
3. Commit the files to the `main` branch.
4. Open **Settings > Pages**.
5. Under **Build and deployment**, choose **Deploy from a branch**.
6. Choose branch **main**, folder **/(root)**, then save.
7. Confirm that `https://shimonamir81.github.io/outlook-font-enforcer/` opens successfully.
8. Confirm that `https://shimonamir81.github.io/outlook-font-enforcer/manifest.xml` downloads/opens.

## Sideload in Outlook

1. Download `manifest.xml` from the published site or from the repository.
2. Open `https://aka.ms/olksideload` in a browser.
3. Select **My add-ins**.
4. Under **Custom Addins**, select **Add a custom add-in > Add from File**.
5. Choose `manifest.xml` and accept the installation prompts.
6. In new Outlook, compose a message and open **Font Enforcer > Target font**.
7. Choose or type the target font and click **Save target font**.

## Important test matrix

Before relying on the add-in, test these cases by sending to a second mailbox:

1. New HTML email with English + Hebrew.
2. New email with an inline image.
3. Reply to a long thread containing inline images in older messages.
4. Reply with a signature logo.
5. Forward a thread containing inline images.
6. Paste text with a different font into your reply and verify the recipient sees the target font.

The design intentionally fails closed. If Outlook's generated HTML cannot be separated safely, the add-in blocks sending and shows an error instead of rewriting historical content.

## Technical notes

- Manifest type: add-in-only XML manifest.
- Send hook: `ItemSend` synchronous event.
- Minimum Mailbox requirement set: 1.10.
- Permission level: ReadWriteItem (no mailbox-wide read/write permission).
- Settings: Outlook roaming settings, with same-origin local storage as a fast local copy.
- No backend is required. GitHub Pages hosts the static files over HTTPS.
