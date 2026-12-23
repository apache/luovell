# Local documentation preview

From the repository root, with Node.js 20+ and Python 3 installed:

```powershell
Push-Location scripts\website
npm ci
npm run build
Pop-Location
py -m http.server 8765 --bind 127.0.0.1 --directory website
```

Open [the documentation](http://127.0.0.1:8765/docs/) or start at [the homepage](http://127.0.0.1:8765/).

Edit the usage content in the root [README](../../README.md), then rerun the build. The generated `website/docs/` directory is ignored by Git. Local repository screenshots are copied into the output. GitHub-hosted screenshots are linked, not loaded by the pages.

The [website workflow](../../.github/workflows/website.yml) runs the same build before publishing the static files from `web` to `asf-site`.
