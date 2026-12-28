# Stage Presentation Studio

A local-first presentation workspace for previewing PowerPoint decks and MP4 videos, adding background audio, and presenting in full screen.

## Run locally

```sh
npm install
npm run dev
```

Open the local URL printed by Vite. Use **Connect a folder** to browse PPTX, MP4, and audio files directly from a folder without uploading them. Your browser asks you to grant read access; the app lists files directly inside the selected folder. Choose **Refresh** to see files added after connecting, or reconnect after reloading the app. Folder access is available in recent Microsoft Edge and Google Chrome versions.

For a two-screen presentation, choose **Projector view**. Move the new window onto the projector display and choose **Enter full screen** there. Keep the presenter window open to control slides and video; changes sync to the projector window locally in your browser. Common PPTX slide transitions—including fades, wipes, pushes, splits, and zooms—play in both views. Supported object entrance and exit effects (fade, fly, wipe, zoom, spin, and appear) play one step at a time when advancing; autoplay also steps through them. Complex motion paths, emphasis effects, and precise PowerPoint click-group timing are not reproduced. Unsupported slide transition styles fall back to a fade.

The app only reads a file when you open it. PowerPoint rendering is provided by `pptx-preview`. The built-in soundtrack options are generated in the browser; choose an audio file from the connected folder or use **Add your own audio** for a separate file.
