# pptx-web

A fast, browser-only PowerPoint `.pptx` viewer built with HTML, CSS, vanilla
JavaScript, Vite, and
[`@aiden0z/pptx-renderer`](https://github.com/aiden0z/pptx-renderer).

The GitHub Pages deployment target is
[costineest.github.io/pptx-web](https://costineest.github.io/pptx-web/).

Files selected from the device stay in the browser and are never uploaded.
Remote URLs are fetched directly first, with a restricted Cloudflare Worker as
a fallback when browser CORS prevents access.

## Table of contents

- [Features](#features)
- [Using the viewer](#using-the-viewer)
- [Keyboard shortcuts](#keyboard-shortcuts)
- [Architecture](#architecture)
- [Why no Web Worker or WASM?](#why-no-web-worker-or-wasm)
- [Performance](#performance)
- [Local development](#local-development)
- [Tests](#tests)
- [Remote URLs and sharing](#remote-urls-and-sharing)
- [GitHub Pages deployment](#github-pages-deployment)
- [Self-hosting with Coolify](#self-hosting-with-coolify-admin-panel-and-public-links)
- [Project structure](#project-structure)
- [Known limitations](#known-limitations)
- [License](#license)

## Features

- Open local `.pptx` files with the file picker or drag and drop; local files
  remain in the browser and are never uploaded.
- Open direct HTTP or HTTPS file URLs with streamed download progress and
  automatic fallback to a restricted CORS proxy when direct access fails.
- Preserve successfully opened remote URLs in the address bar as reloadable,
  shareable `?url=` links, including remote URLs with their own query strings;
  opening a local file removes stale remote URL state.
- Load a shared presentation automatically when the page opens with a `url`
  query parameter.
- Scroll slides as a continuous, PDF-like vertical document with windowed
  rendering for large presentations.
- Browse progressively rendered thumbnails, track the active slide, and
  collapse the thumbnail sidebar when more viewing space is needed.
- Navigate with thumbnails, previous/next buttons, a typed slide number,
  keyboard shortcuts, or horizontal touch swipes.
- Search presentation text case-insensitively, move forward or backward
  through wrapping results, and highlight the matching slide element.
- Zoom from 25% to 250% in 10% steps, reset to a fitted 100% view, and enter
  fullscreen presentation mode.
- Show determinate progress when the file size is known, report proxy fallback
  and rendering status, and allow active work to be cancelled.
- Abort stale work when another presentation is opened and dispose previous
  viewer, thumbnail, and search-highlight resources.
- Reject unsupported URL protocols, invalid or empty files, legacy `.ppt`
  files, files larger than 200 MB, and unsafe ZIP expansion.
- Adapt the interface for desktop, mobile, touch, reduced-motion, and
  forced-colors environments, with native dialogs and labelled controls.

## Using the viewer

To open a local presentation, select **Open file** and choose a `.pptx`, or drag
the file anywhere onto the page. The file is read locally and does not leave
the device.

To open a remote presentation, select **Open URL**, paste a direct HTTP or
HTTPS `.pptx` response, and select **Open presentation**. After it renders, the
address bar contains a shareable link that will reopen the same presentation.

Once a presentation is open, scroll the document normally or use the
thumbnails, slide counter, navigation buttons, search box, zoom controls, fit
button, and fullscreen button. On a touch device, swipe left or right across
the presentation to change slides.

## Keyboard shortcuts

| Shortcut | Action |
| --- | --- |
| `Ctrl+O` or `Command+O` | Open the local file picker |
| `/` | Focus presentation search |
| `Enter` in search | Open the next search result |
| `Shift+Enter` in search | Open the previous search result |
| `Right Arrow`, `Page Down`, or `Space` | Go to the next slide |
| `Left Arrow` or `Page Up` | Go to the previous slide |
| `Home` | Go to the first slide |
| `End` | Go to the last slide |
| `F` | Enter or exit fullscreen mode |

## Architecture

The renderer parses PresentationML and produces browser-native HTML/SVG DOM.
Its supported model includes text and style inheritance, shapes, images,
tables, charts, SmartArt fallback data, groups, themes, backgrounds, and
gradients.

The application has three main JavaScript modules:

1. [`src/source.js`](./src/source.js) normalizes local and remote presentations
   into the same bounded `ArrayBuffer` contract. It validates the ZIP signature,
   streams URL responses with progress, enforces a 200 MB compressed-file
   limit, supports cancellation, and retries eligible HTTPS URLs through the
   configured CORS proxy after an eligible direct request fails.
2. [`src/url-state.js`](./src/url-state.js) creates safe, readable viewer URLs
   for remote presentations and removes stale remote state when a local file is
   opened.
3. [`src/main.js`](./src/main.js) owns the viewer lifecycle and UI. It loads the
   renderer dynamically, renders slides as a windowed vertical document,
   mounts thumbnails as they approach the sidebar viewport, and disposes
   renderer resources when another file is opened.

The separately deployed Cloudflare Worker is only a fallback transport for
eligible remote URLs. Local files and CORS-enabled remote hosts do not use it.

### Why no Web Worker or WASM?

The chosen renderer builds DOM/SVG and relies on browser DOM parsing, so the
rendering phase belongs on the main thread. A separate outline worker would
unzip the presentation a second time, increasing CPU and peak memory. Lazy
slide/media parsing and windowed document rendering avoid most initial work
without that duplication.

A LibreOffice-class WASM engine would add a much larger download, startup cost,
and memory footprint. It is a potential fallback only when fidelity for
unsupported PowerPoint effects matters more than startup performance.

## Performance

- The application entry is about 18.2 kB minified and 6.5 kB gzip.
- The renderer is isolated in a lazy chunk and prefetched during idle time.
- `lazySlides` and `lazyMedia` defer unvisited content.
- Windowed document mode mounts only slides near the right-hand scrollport.
- `IntersectionObserver` progressively mounts thumbnail previews.
- New opens abort stale fetch and rendering work.
- `RECOMMENDED_ZIP_LIMITS` guards against oversized ZIP entries and
  decompression bombs.

## Local development

Node.js 22 or newer is recommended.

```bash
npm install
npm run dev
```

Because the production base path is `/pptx-web/`, Vite serves the development
app at:

```text
http://localhost:5173/pptx-web/
```

Create and inspect a production build with:

```bash
npm run build
npm run preview
```

## Tests

The canonical fixture is the 89-slide, 19.1 MB Chapter 1 presentation from
Kurose and Ross's _Computer Networking: A Top-Down Approach_, 9th edition:

[Chapter_1_v9.0.pptx](https://gaia.cs.umass.edu/kurose_ross/ppt-9e/Chapter_1_v9.0.pptx)

A pinned copy lives at
[`test/fixtures/chapter-1-v9.0.pptx`](./test/fixtures/chapter-1-v9.0.pptx)
so unit tests remain deterministic. The tests verify its exact size and SHA-256
digest in addition to synthetic validation, streaming, CORS fallback, and
shareable URL cases.

```bash
# Deterministic unit tests, including the pinned real presentation
npm test

# Network integration test for the deployed CORS proxy fallback
npm run test:remote
```

The UMass host currently does not return an `Access-Control-Allow-Origin`
header. The app first tries that URL directly, then retries through the
restricted Cloudflare Worker. The pinned fixture is used only by automated
tests and is not included in the GitHub Pages artifact.

## Remote URLs and sharing

The URL dialog accepts HTTP and HTTPS direct file responses. Direct access is
attempted first; eligible HTTPS URLs fall back to the configured CORS proxy. A
presentation can also be opened at startup with the `url` query parameter:

```text
https://costineest.github.io/pptx-web/?url=https://gaia.cs.umass.edu/kurose_ross/ppt-9e/Chapter_1_v9.0.pptx
```

To open your own presentation this way:

1. Start with the viewer URL: `https://costineest.github.io/pptx-web/`.
2. Add `?url=` followed by the direct HTTPS URL of the `.pptx` file.
3. URL-encode the nested file URL when it contains its own query parameters or
   other reserved characters. The viewer does this automatically for links
   opened through the URL dialog.
4. Open or share the completed viewer URL. The presentation loads
   automatically when the page opens.

The example above opens the Chapter 1 presentation directly in the deployed
viewer. You can also open the viewer normally and paste a direct file URL into
the URL dialog. After the presentation opens successfully, the address bar is
updated with the same `?url=` link so it can be copied, shared, or reloaded.

Sharing pages from Google Drive, SharePoint, and similar services are usually
not direct file responses. They need a provider-specific direct link or a
server-side proxy that explicitly allows the viewer origin.

## GitHub Pages deployment

[`deploy-pages.yml`](./.github/workflows/deploy-pages.yml) tests and builds the
application on every push to `main`, then publishes `dist/` through GitHub
Pages.

For the first deployment, open the repository on GitHub and select:

```text
Settings > Pages > Build and deployment > Source > GitHub Actions
```

The workflow needs only the standard Pages permissions declared in the file.
No repository secret is required. The Cloudflare Worker is deployed and managed
separately from this Pages workflow.

## Self-hosting with Coolify (admin panel and public links)

Besides the GitHub Pages viewer, this repository contains a small Node.js
server ([`server/`](./server)) and a [`Dockerfile`](./Dockerfile). Together
they give you:

- **Admin panel** at `/admin`: upload a `.pptx`, choose a title and a slug,
  replace a file later (the link stays the same), rename, download or delete.
- **Public links** at `/p/<slug>`: anyone with the link sees the presentation
  in the viewer, no login needed.
- **Raw files** at `/files/<slug>` (add `?download=1` to download).
- **Presentation mode** on `/p/<slug>`: the slides fill the whole screen,
  without toolbars or thumbnails. On phones the first tap switches to real
  fullscreen where the browser allows it (Android; iPhones don't support it
  for web pages).
- **Cover page** (optional): one wide image for desktop and one tall image for
  phones. Scrolling or swiping zooms into the cover, and the slides appear.
- **Social media previews**: every `/p/<slug>` page has its own title,
  description and preview image (Open Graph and Twitter Card tags), so links
  look good on WhatsApp, LinkedIn, Facebook, X, Slack and similar.
- **Shared editing** (optional, with [ONLYOFFICE Docs](https://www.onlyoffice.com/docs-community)):
  create a secret edit link per presentation. Everyone with it edits together
  in the browser, like Google Slides, and saved changes appear on the public
  `/p/<slug>` link automatically.
- Files are stored in `/data` inside the container, so they survive restarts
  and redeploys as long as `/data` is a persistent volume.

### Deploy on Coolify

1. In Coolify, open your project and choose **+ New > Public Repository** (or
   **Private Repository (with GitHub App)** if the repository is private).
   Paste the repository URL and pick the branch.
2. Set **Build Pack** to **Dockerfile**. Coolify finds the `Dockerfile` in the
   repository root.
3. Under **Network**, set **Ports Exposes** to `3000`.
4. Under **Domains**, enter the address you want, for example
   `https://slides.example.com`. Point a DNS `A` record for that name at your
   server (or at your Cloudflare Tunnel). Coolify creates the HTTPS
   certificate automatically.
5. Under **Environment Variables**, add:

   | Name | Value | Notes |
   | --- | --- | --- |
   | `ADMIN_PASSWORD` | a long random password | Required. Without it `/admin` stays disabled. |
   | `ADMIN_USER` | `admin` | Optional, default `admin`. |
   | `MAX_UPLOAD_MB` | `200` | Optional upload limit in MB. |
   | `SITE_NAME` | `My Slides` | Optional name shown in link previews (`og:site_name`). |
   | `ONLYOFFICE_URL` | `https://office.example.com` | Optional, for shared editing. See below. |
   | `ONLYOFFICE_JWT_SECRET` | same as ONLYOFFICE's `JWT_SECRET` | Optional, for shared editing. |
   | `ONLYOFFICE_APP_URL` / `ONLYOFFICE_INTERNAL_URL` | `http://pptx-web:3000` / `http://onlyoffice` | Optional direct container addresses; set by `docker-compose.yml`. |
   | `PUBLIC_URL` | `https://slides.example.com` | Optional. Address used in link previews. Without it, the address the visitor used is taken from the proxy headers, which works on Coolify. |

6. Under **Persistent Storage**, click **+ Add** and create a **Volume** with
   name `pptx-data` and destination path `/data`. **Do this before the first
   upload**, otherwise files are lost when the container is redeployed.
7. Click **Deploy**. When it is green, open `https://slides.example.com/admin`,
   log in with `ADMIN_USER` / `ADMIN_PASSWORD`, and upload your first file.

If you use Cloudflare in front of Coolify, note that the free Cloudflare plan
limits a single upload to 100 MB. Larger decks must be uploaded through a
domain that does not go through the Cloudflare proxy, or `MAX_UPLOAD_MB`
should be kept below 100.

### Social media previews

For each presentation the admin panel lets you set:

- **Title**: used as page title and preview headline.
- **Description**: the short text under the headline (max 300 characters).
- **Preview image**: upload a JPG, PNG or WebP, ideally 1200 × 630 pixels.
  Without one, the small preview picture PowerPoint saves inside every
  `.pptx` is used, and without that a default image.

Social networks cache previews. After changing the image or text, use the
[Facebook Sharing Debugger](https://developers.facebook.com/tools/debug/) or
[LinkedIn Post Inspector](https://www.linkedin.com/post-inspector/) to refresh
the preview of a link that was already shared.

### Cover pages

In the admin panel (on upload, or later in **Edit**) you can add:

- **Desktop / landscape** cover, for example 1920 × 1080.
- **Mobile / portrait** cover, for example 1080 × 1920.

Phones held upright get the mobile image, everything else the desktop image.
If you upload only one, it is used everywhere. Max 10 MB each, JPG, PNG or
WebP. Without a separate social media preview image, the desktop cover is also
used as the link preview.

### Easiest: pptx-web and ONLYOFFICE together (Docker Compose)

[`docker-compose.yml`](./docker-compose.yml) starts both apps in one Coolify
resource. Coolify generates the shared secret for you, and the two containers
talk to each other directly (no detour through the internet or Cloudflare).

1. Coolify: **+ New > Public Repository**, URL
   `https://github.com/K0rnhulio/pptx-web`, branch `main`.
2. **Build Pack: Docker Compose** (file `docker-compose.yml`).
3. Domains for the two services:
   - **pptx-web**: `http://slides.example.com:3000` (the `:3000` tells
     Coolify the app's port; visitors don't see it)
   - **onlyoffice**: `http://office.example.com`
4. Environment variables:
   - `ADMIN_PASSWORD`: your admin password
   - `PUBLIC_URL`: `https://slides.example.com`
   - `ONLYOFFICE_URL`: `https://office.example.com`
   - `SERVICE_PASSWORD_64_ONLYOFFICE` is filled in by Coolify automatically.
5. **Deploy**. The first start of ONLYOFFICE takes 1–2 minutes.

Behind a **Cloudflare Tunnel**, use `http://` domains in Coolify as above
(Cloudflare adds https) and add one Published application route per domain
(`slides` and `office`, both to `http://localhost:80`). The free Cloudflare
plan limits uploads to 100 MB per file.

### Shared editing with ONLYOFFICE

ONLYOFFICE Docs is a separate app that shows a PowerPoint-like editor in the
browser. pptx-web gives it the file and gets the edited file back. With the
Docker Compose setup above it is already included. To run ONLYOFFICE as a
separate Coolify app instead:

1. In Coolify, choose **+ New > Docker Image** and enter
   `onlyoffice/documentserver:latest`.
2. **Ports Exposes**: `80`. **Domain**: for example `https://office.example.com`
   (its own subdomain, DNS like the first one).
3. **Environment Variables**: `JWT_SECRET` = a long random text (at least 32
   characters). Keep it, you need it again in step 5.
4. **Persistent Storage** (recommended): volumes for `/var/www/onlyoffice/Data`
   and `/var/lib/onlyoffice`. Deploy and wait 1–2 minutes until
   `https://office.example.com/healthcheck` shows `true`.
5. In the **pptx-web** app add `ONLYOFFICE_URL=https://office.example.com` and
   `ONLYOFFICE_JWT_SECRET=` the same secret, then redeploy.
6. In `/admin`, click **Edit** on a presentation and **Create edit link**.
   Share that link only with people who may edit. **New link** makes the old
   one stop working, **Turn off edit link** disables editing.

How saving works: changes are saved inside ONLYOFFICE immediately. About 10
seconds after the last person closes the editor, ONLYOFFICE sends the new
`.pptx` to pptx-web, which replaces the file. The **Save** button in the
editor saves to pptx-web right away.

Notes:

- ONLYOFFICE needs about 2–4 GB of RAM. The free Community Edition allows up
  to 20 people editing at the same time.
- ONLYOFFICE downloads the file from pptx-web through its public address, so
  both domains must be reachable from the server itself.
- Uploading a new file with **Replace** while someone is editing ends their
  session: they have to reload the edit link.

### Run the server locally

```bash
npm install
npm run build:server            # builds the viewer for the server (base path /)
ADMIN_PASSWORD=secret DATA_DIR=./data npm start
```

Then open <http://localhost:3000/admin> (user `admin`, password `secret`).

### Backups

Everything lives in the `/data` volume: `presentations.json` (titles,
descriptions and slugs), `files/<slug>.pptx`, `covers/<slug>.*` and `page-covers/<slug>-*`. Back up that volume, for example with
Coolify's volume backup or by copying the folder on the host.

## Project structure

```text
.
|-- .github/workflows/deploy-pages.yml
|-- .dockerignore
|-- .gitignore
|-- Dockerfile
|-- docker-compose.yml   (pptx-web + ONLYOFFICE in one stack)
|-- LICENSE
|-- README.md
|-- index.html
|-- integration/remote-source.mjs
|-- package-lock.json
|-- package.json
|-- server/
|   |-- admin/            (admin panel: index.html, admin.js, admin.css)
|   |-- app.js            (routes, uploads, storage)
|   |-- index.js          (entry point, reads environment variables)
|   |-- jwt.js            (signed tokens for ONLYOFFICE)
|   |-- meta.js           (social media tags, .pptx thumbnail, image checks)
|   `-- public/og-default.png
|-- src/
|   |-- hosted.js         (presentation mode and cover page for /p/<slug>)
|   |-- main.js
|   |-- source.js
|   |-- styles.css
|   `-- url-state.js
|-- test/
|   |-- fixtures/chapter-1-v9.0.pptx
|   |-- hosted.test.js
|   |-- server.test.js
|   |-- source.test.js
|   `-- url-state.test.js
`-- vite.config.js
```

## Known limitations

- Legacy binary `.ppt` files are not supported.
- PowerPoint animations, transitions, macros, and some proprietary effects do
  not have complete browser equivalents.
- Rendering can differ when a presentation uses fonts unavailable on the
  viewer's device.
- EMF content with embedded PDF previews needs the renderer's optional
  `pdfjs-dist` integration, which is intentionally excluded from the default
  bundle.

## License

[MIT](./LICENSE)
