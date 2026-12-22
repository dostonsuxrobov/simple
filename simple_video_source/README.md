# simple video

`simple_video_source` is the standalone video-viewer component used by the unified **simple** app. It is an Electron + Vite + React project and stays local-first: videos are read directly from disk and are never uploaded.

## Features

- Opens videos from the file picker, the command line or a file association, the recent list, or drag and drop.
- Play/pause, timeline seeking, frame-by-frame stepping, loop, volume, mute, playback speed, fullscreen, and Fit / Fill / Actual size.
- Remembers where each recent video was stopped and resumes there, with **Start over** one click away. The first 5 seconds and the end of a video are not remembered.
- Goes to the previous or next video in the same folder, in the order a file manager shows them.
- Loads SRT and WebVTT subtitles from the menu or by dropping them on the open video (UTF-8, UTF-16 or Windows-1252).
- Shows duration, pixel dimensions, container, file size, modification time, and file location.
- **Export As** saves lossless PNG frames, compact JPEG frames, and byte-for-byte copies in the original video format.
- Prints the current decoded frame after a live paper preview with printer, paper, orientation, margins, Fit / Fill / Actual / custom scaling, color or black-and-white output, and optional frame details. The default printer is preselected, or the first one that is ready when the system has no default. No second system dialog is opened.
- Keeps a bounded 12-item recent-video list in Electron's per-user application data. A list that cannot be saved never stops a video from opening.
- Supports multi-file drops by opening additional videos in separate windows.
- Hides the controls and the pointer while a video plays undisturbed. Playback updates only the seek bar, and nothing is drawn over the video while the controls are hidden.
- Uses a sandboxed preload bridge with context isolation; the renderer has no Node.js or raw filesystem access.

## Supported routing extensions

`.mp4`, `.m4v`, `.webm`, `.ogv`, `.mov`, `.mkv`

An extension identifies the container, not the codecs inside it. Actual playback depends on the codecs supported by the Electron/Chromium build and the computer. MP4/M4V with H.264 + AAC and WebM with VP8/VP9/AV1 + Opus are the most portable choices. MOV and MKV files are routed here, but unsupported codecs produce a clear in-app message. `.ogg` is intentionally excluded because it is ambiguous with audio-only Ogg files; video Ogg uses `.ogv`.

Still-image exports use the currently decoded frame at its native pixel dimensions. Video-to-video and video-to-audio transcoding are intentionally not shown because this build does not bundle a media encoder; a copied video always retains its real original extension and bytes.

## Keyboard shortcuts

| Action | Shortcut |
| --- | --- |
| Open | `Ctrl+O` |
| Export As | `Ctrl+Shift+E` |
| Print current frame | `Ctrl+P` |
| Play/pause | `Space` or `K` |
| Seek 5 seconds | `Left` / `Right` |
| Seek 10 seconds | `J` / `L` |
| Volume | `Up` / `Down` |
| Mute | `M` |
| One frame back/forward | `,` / `.` |
| Playback speed | `[` / `]` |
| Start/end | `Home` / `End` |
| Loop | `R` |
| Subtitles on/off (or load) | `C` |
| Video information | `I` |
| Previous/next video in the folder | `P` / `N` |
| Copy current frame | `Ctrl+C` |
| Fullscreen | `F` |
| Shortcut reference | `?` |

## Development and verification

```sh
npm install
npm run dev
npm test
npm run build:web
```

`npm run build` runs the focused tests, validates TypeScript, creates the production renderer, and packages a portable Windows executable. `npm run build:dir` creates an unpacked build for quick packaged-mode checks.

The look comes from the shared theme in `simple/shared/renderer/shadcn.css`, which `src/styles.css` imports directly, so this folder needs its sibling `simple/` to build. The scripts in `scripts/` drive the real app and create their clips with FFmpeg; on a computer without it, `qa:export` and `qa:context-menu` accept a ready clip in `SIMPLE_VIDEO_QA_FIXTURE` (320 x 180, 2 seconds, first half blue, second half red).

The pure routing contract lives in `electron/routing.cjs`; the unified launcher can consume the exact extension list without parsing the UI. Command-line arguments are resolved against the launching process's working directory, filtered by that list, de-duplicated case-insensitively on Windows, and opened in stable input order.
