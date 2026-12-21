SLIDE SHORTCUTS FOR POWERPOINT

You need PowerPoint for Microsoft 365, version 2601 or later
(2604 on the Monthly Enterprise Channel). Check under File > Account.

1. PUT THE FILES ONLINE
PowerPoint loads add-ins from an https address. Any static web host works.
With GitHub Pages:
  a. On github.com, create a new public repository, e.g. "ppt-shortcuts".
  b. Choose "uploading an existing file" and drag in all files from this
     folder (the files themselves, not the folder). Commit.
  c. Go to Settings > Pages. Under Branch choose "main", then Save.
  d. After a minute or two, open https://YOURNAME.github.io/ppt-shortcuts/
The files hold only the add-in code. Your slides are never uploaded there.
If you would rather not use a public site, ask IT for an internal https host.

2. INSTALL
Open that address, download manifest.xml and follow the steps on the page.

If there is no "Upload My Add-in" in your PowerPoint, ask IT to deploy
manifest.xml to you from the Microsoft 365 admin center (Integrated apps).

3. CHANGE THINGS
Open "Slide shortcuts" on the Home tab. Click a key combination and press the
new one. Changes save straight away.

IF A SHORTCUT DOES NOTHING
- Click on the slide first, so that the pane is not active.
- Open the Slide shortcuts pane once. It shows any error message.
- To answer PowerPoint's "which action" question again, search for
  "Reset Office Add-ins shortcut preferences" in the search box at the top.
