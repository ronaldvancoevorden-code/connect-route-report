# Route Report: Trimble Connect project extension

Creates a route survey report (Word, Dutch) from BCF topics, their saved views and the view annotations.

Status: prototype. Tested only against a simulated Connect, not yet inside a real project.

## Publish on GitHub Pages
1. Check that you may publish this code and the Trimble logo: the Pages site must be reachable without a GitHub login, because Connect fetches the manifest directly.
2. Create a repository, for example `connect-route-report`.
3. "Add file" > "Upload files": drag in everything from this folder, keeping the `vendor` folder. Commit.
4. Settings > Pages > Source "Deploy from a branch", branch `main`, folder `/ (root)`. Save.
5. Note the site address GitHub shows.
6. Edit `manifest.json`: replace both `https://YOUR-GITHUB-HOST/YOUR-REPO` with that address. Commit.
7. Open `<site address>/manifest.json` in a private browser window. It must show without a login.

## Add to Connect (project administrator)
1. The Trimble developer guide says to create an Extension App in the Developer Console first.
2. Project > Settings > Apps & Capabilities (or Extensions) > + Add Custom > paste the manifest address. Enable it.
3. Open "Route Report" in the left menu and allow access to your access token.

## Use
Fill in the transport details, "Load topics", untick what you do not need, "Create Word report".

## Check before using a report
- Compare each measurement with Connect. Values are calculated from the stored points.
- Check that every annotation on screen is listed.
- The overview page is a schematic of view positions, not a map.

## Privacy and security
- The access token stays in the browser's memory and is sent only to *.connect.trimble.com.
- Transport details are remembered in your browser's local storage.
- No data goes to GitHub; it only serves the files.

## Problems
Open "Diagnostics" at the bottom of the page and copy the lines. They contain addresses and status codes, not your token.
`BLOCKED` means the browser refused the request (network or CORS).
