# Social Schedule – Word add-in (Outlier Comms)

Writes the Social Schedule app's automatic notes (Scheduled / Posted, Q for SY, SY reply) and green dates into a Word schedule **while it is open**. When a doc is open, SharePoint locks it and the server can't write; the server puts those items in the SharePoint list **Word Pending Notes**, and this add-in writes them through Word as the signed-in person, then marks them Done.

- Hosted on GitHub Pages: https://justinlowecalypso.github.io/outlier-word-addin/
- These files contain **no data, passwords or keys**. The client ID, tenant ID and site ID in `config.js` are identifiers, not secrets.
- Sign-in: Microsoft's Nested App Authentication (`msal-browser.min.js`, v5.31.2), using the account already signed in to Word. Graph scopes (delegated): `Sites.Selected` (granted on the Outlier Comms site only) and `User.Read`.
- Works in Word on the web, Windows and Mac (current Microsoft 365).
- Deployment: Microsoft 365 admin centre > Settings > Integrated apps > Upload custom apps > `manifest.xml`, assigned to Sue and Justin.

Files: `manifest.xml`, `taskpane.html/.js/.css`, `commands.html`, `config.js`, `assets/` icons.

Version history: 1.0.0 (16 Dec 2026) - first version. 1.0.1 - client ID of Entra app "Outlier Word Add-in" (e4d408bd-ad34-4156-a6f8-a6815bfba587).
1.1.0 - sign-in: Word's own sign-in where available, otherwise Office's sign-in window (auth.html) opened on a click (Firefox blocked the old pop-up); never opens windows by itself.
1.1.1 - Word's own sign-in is used only silently; anything needing a click goes to Office's sign-in window (first click in Firefox opened the panel page in a pop-up).
1.2.0 - adds a row for a post made in the app (RowCells items): next to the right row, copying its font, plus the spacer row; never copies the green.
1.2.1 - script/style links carry ?v=<version> so desktop Word fetches new files when the version changes (it kept serving its cached v1.1.1). When releasing: bump the ?v= in taskpane.html and auth.html along with config.js.
1.2.2 - several new rows next to the same row are added in date order (uses the row date the app sends from v0.9.5).
Note: the v1.2.2 commit (4382be4, 17 Dec) was pushed with the message 'v0.9.6 – Post and Review numbers shown...' by mistake; its content is v1.2.2. Tagged v1.2.2.
1.2.3 - the date line is the first paragraph that isn't struck through (Justin keeps old dates struck out for history); green goes there.
