# Stage Presentation Studio

A local-first, single-screen presentation studio for PowerPoint decks (`.pptx`), MP4 videos (`.mp4`), and local background audio—with dual-screen projector sync, wireless presenter clicker support, and QR-code phone remote control.

## Run locally

```sh
npm install
npm run dev
```

Open the local URL printed by Vite (the dev server binds to `--host 0.0.0.0` on port `5173` by default so devices on the same Wi-Fi/LAN can connect).

For a production build and preview:

```sh
npm run build
npm run preview
```

## Features

- **PowerPoint slides & effects:** Renders `.pptx` decks locally with `pptx-preview`, supporting common slide transitions (`fade`, `push`, `wipe`, `split`, `zoom`, `wheel`, etc.) and object entrance/exit animations (`fade`, `fly`, `wipe`, `zoom`, `spin`, `appear`). Large decks use an LRU cache and background preloading for fast switching.
- **Slides column & hide/skip:** Browse slide thumbnails in the left **Slides** column. Click once to jump to a slide, or double-click to hide/unhide it (`HIDDEN` slides are skipped during navigation).
- **Media sequence (`Slide → Video → Slide`):** Queue multiple `.pptx` and `.mp4` files in the bottom **Media sequence** dock (or load them automatically via **Connect a folder**), reorder items, and switch between slides and videos seamlessly.
- **Screen aspect modes:** Choose `Auto`, `16:9 Widescreen`, `4:3 Standard`, or `4:3 Squeeze (Horizontal)` to match your projector or LED screen.
- **Projector view:** Open a dedicated second-screen window synced via `BroadcastChannel`. Fullscreen mode hides all control bars for a clean projection.
- **Phone remote via QR code:** Click **Phone remote** to display a LAN QR code (`remote.html` over SSE/HTTP). Control slides, effects, video playback, music, and **Media sequence** from your phone; rotate your phone to **landscape** to jump to or double-tap hide slides.
- **Wireless presenter clicker support:** Supports `PageDown`/`PageUp`, arrow keys, `Enter`/`Space`/`Backspace`, `F5`/`Esc` (fullscreen), and `.`/`B` (blackout screen)—even when the Projector window has focus. During `.mp4` playback, clicker buttons toggle Play/Pause.
- **Local audio & smooth fade:** Connect an audio folder (**Connect audio folder**) or pick a local audio file (**Add your own audio**), with a **Fade** button (1.5s fade-out) and automatic fade-out when an `.mp4` video starts playing.

## Project structure

```text
├── README.md
├── index.html                  # Main presenter studio entry
├── projection.html             # Main & wing projector display entry
├── remote.html                 # Phone / tablet QR remote entry
├── vite.config.js              # Vite configuration & multi-page inputs
├── package.json
├── public/
│   └── brand-logo.jpg          # Brand logo & favicon
├── server/
│   ├── remote-server-plugin.js # LAN SSE/HTTP remote relay & PowerPoint HD API
│   └── render-pptx.ps1         # Windows PowerPoint COM slide exporter
└── src/
    ├── presenter/              # Main studio UI & controls (app.js, styles.css)
    ├── projector/              # Main & wing display renderer (projection.js, projection.css)
    ├── remote/                 # Mobile remote controller (remote.js, remote.css)
    └── effects/                # PPTX slide transitions & object animations
```

## Privacy

All slides, videos, and audio files stay on your device and are read locally in the browser without uploading to external servers. Folder access (`showDirectoryPicker`) requires a recent version of Google Chrome or Microsoft Edge.
