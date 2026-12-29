# Stage Presentation Studio

A local-first, single-screen presentation studio for PowerPoint decks (`.pptx`), PDFs (`.pdf`), images (`.png`, `.jpg`, `.webp`), MP4 videos (`.mp4`), and local background audio—with main & wing projector sync, wireless presenter clicker support, and QR-code phone remote control.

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

- **PowerPoint, PDF & Image support:** Renders `.pptx` decks locally with `pptx-preview` (or PowerPoint HD on Windows) and `.pdf` documents with `pdfjs-dist`, plus `.png`/`.jpg`/`.webp`/`.gif` images. Supports slide/page thumbnails, double-click `HIDDEN` skip, and object/slide effects.
- **Media sequence (`Slide → PDF → Image → Video`):** Queue multiple `.pptx`, `.pdf`, image, and `.mp4` files in the bottom **Media sequence** dock (or load them automatically via **Connect a folder**), reorder items, and switch seamlessly.
- **Video Loop & Remaining Time:** Toggle **Loop** for `.mp4` motion backgrounds and monitor elapsed/remaining time (`-MM:SS`) on both the Presenter and Phone Remote.
- **Main & Wing Projectors (3-screen stage):** Open dedicated **Main screen**, **Left wing**, and **Right wing** windows synced via `BroadcastChannel`. Wing displays support **Mirror main**, **Brand logo**, **Title banner**, or **Custom file…**, with independent aspect ratios (`16:9`, `4:3`, `4:3 Squeeze`, `16:10`, `1:1`, `21:9`, `2.35:1`, `9:16`, `3:4`, `2:3`, `1:2`).
- **Freeze & Standby / Custom Logo:** Use **Freeze** to hold the current image on the Main projector while browsing silently on the Presenter, and **Standby** to switch the Main projector to a customizable backdrop/logo (persisted in `localStorage`).
- **Save / Load Show & F5 Auto-Restore:** Export and import show setups (`.json`) including sequence order, hidden slides, aspect ratios, wing modes, and loop state. Folder handles and the active slide are persisted via `IndexedDB` + `localStorage` to restore automatically after a page reload (`F5`).
- **Phone remote via QR code:** Click **Phone remote** to display a LAN QR code (`remote.html` over SSE/HTTP). Control slides, effects, video playback/loop, Freeze, Standby, music, screens, and **Media sequence** from your phone or tablet.
- **Wireless presenter clicker support:** Supports `PageDown`/`PageUp`, arrow keys, `Enter`/`Space`/`Backspace`, and `F5`/`Esc` (fullscreen). During `.mp4` playback, clicker buttons toggle Play/Pause.
- **Local audio & smooth fade:** Connect an audio folder (**Connect audio folder**) or pick a local audio file (**Add your own audio**), with a **Fade** button (1.5s fade-out) and automatic fade-out when an `.mp4` video starts playing.

## Deployment Note (Vercel / Static Hosting)

The core studio (`index.html` and `projection.html` — local `.pptx`, `.pdf`, images, `.mp4`, audio, Freeze/Standby, and multi-screen `BroadcastChannel` sync) can be deployed as a static Vite build (`npm run build` -> `dist/`). Note that **Phone Remote** (`/api/remote/*` LAN SSE relay) and **PowerPoint HD** (`/api/render-pptx` Windows COM) require running the local Node/Vite server (`npm run dev` or `npm run preview`).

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
