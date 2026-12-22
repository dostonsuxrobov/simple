import {
  Captions,
  Check,
  CircleAlert,
  Copy,
  Download,
  FileVideo2,
  FolderOpen,
  Image as ImageIcon,
  Info,
  Keyboard,
  Maximize,
  Minimize,
  Minus,
  MoreHorizontal,
  Pause,
  Play,
  Plus,
  Printer,
  Repeat,
  SkipBack,
  SkipForward,
  Square,
  Volume1,
  Volume2,
  VolumeX,
  X,
} from 'lucide-react'
import { useCallback, useEffect, useRef, useState, type CSSProperties, type DragEvent } from 'react'
import brandIcon from '../public/brand-icon.png'
import { PrintDialog } from './PrintDialog'
import { Timeline } from './Timeline'
import { formatTime } from './format'
import { stepFrame, videoFrameSeek, type FramePosition } from './frameStep'
import { toWebVtt } from './subtitles'
import { waitForPresentedFrame } from './frameCapture'

const SUPPORTED_EXTENSIONS = ['mp4', 'm4v', 'webm', 'ogv', 'mov', 'mkv']
const SUBTITLE_EXTENSIONS = ['srt', 'vtt']
const PLAYBACK_RATES = [0.25, 0.5, 0.75, 1, 1.25, 1.5, 1.75, 2]
type FitMode = 'contain' | 'cover' | 'actual'
const FIT_MODES: [FitMode, string][] = [['contain', 'Fit'], ['cover', 'Fill'], ['actual', 'Actual size']]
type FrameFormat = 'png' | 'jpeg'
type ExportOperation = FrameFormat | 'copy'
type FrameContextMenu = { x: number; y: number }
/** The controls and the pointer disappear after this long without input while a video plays. */
const CONTROLS_IDLE_MS = 2600
/** Playback positions are also saved now and then, in case the computer goes down. */
const POSITION_SAVE_MS = 20_000
type Toast = { text: string; action?: { label: string; run: () => void } }

const hasExtension = (filePath: string, extensions: string[]) => extensions.some((extension) => filePath.toLowerCase().endsWith(`.${extension}`))

function formatBytes(bytes: number) {
  if (!Number.isFinite(bytes) || bytes < 1) return '0 B'
  const units = ['B', 'KB', 'MB', 'GB', 'TB']
  const unit = Math.min(Math.floor(Math.log(bytes) / Math.log(1024)), units.length - 1)
  const value = bytes / 1024 ** unit
  return `${value.toFixed(value >= 10 || unit === 0 ? 0 : 1)} ${units[unit]}`
}

function friendlyDate(timestamp: number) {
  const value = new Date(timestamp)
  const today = new Date()
  if (value.toDateString() === today.toDateString()) {
    return value.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' })
  }
  return value.toLocaleDateString([], { month: 'short', day: 'numeric', year: value.getFullYear() === today.getFullYear() ? undefined : 'numeric' })
}

function errorMessage(error: unknown) {
  if (error instanceof Error) return error.message.replace(/^Error invoking remote method '[^']+':\s*/i, '')
  return String(error || 'Something went wrong.')
}

function playbackErrorMessage(code?: number) {
  if (code === 1) return 'Playback was interrupted before it could begin.'
  if (code === 2) return 'The video could not be read. It may have moved or become unavailable.'
  if (code === 3) return 'The video appears damaged or could not be decoded.'
  return 'This video container opened, but its codec is not supported by this computer.'
}

/** Shown instead of the codec message when the file itself is gone or unreadable. */
const FILE_UNREADABLE_MESSAGE = 'The video file could not be found or read. It may have been moved, renamed or deleted.'

function canvasBlob(canvas: HTMLCanvasElement, type: 'image/png' | 'image/jpeg', quality?: number) {
  return new Promise<Blob>((resolve, reject) => {
    canvas.toBlob((blob) => {
      if (blob) resolve(blob)
      else reject(new Error('This frame could not be encoded as an image.'))
    }, type, quality)
  })
}

function App() {
  const videoRef = useRef<HTMLVideoElement>(null)
  /** The frame menu or the More menu; only one is open at a time. */
  const menuRef = useRef<HTMLDivElement>(null)
  const hideControlsTimer = useRef<ReturnType<typeof setTimeout> | null>(null)
  const dragDepth = useRef(0)
  const printOpeningRef = useRef(false)
  const openRequestRef = useRef(0)
  const ratePickedByPointer = useRef(false)
  const lastActivity = useRef(0)
  /** The file whose position the video element on screen stands for. */
  const playingPath = useRef<string | null>(null)
  const playWhenLoaded = useRef(false)
  const frameRef = useRef<(FramePosition & { at: number }) | null>(null)
  const stepping = useRef(false)
  const lastPointer = useRef({ x: -1, y: -1 })
  const [file, setFile] = useState<VideoFilePayload | null>(null)
  const [openGeneration, setOpenGeneration] = useState(0)
  const [recents, setRecents] = useState<RecentVideo[]>([])
  const [loading, setLoading] = useState(false)
  const [playing, setPlaying] = useState(false)
  const [duration, setDuration] = useState(0)
  const [volume, setVolume] = useState(0.8)
  const [muted, setMuted] = useState(false)
  const [rate, setRate] = useState(1)
  const [fit, setFit] = useState<FitMode>('contain')
  const [resolution, setResolution] = useState({ width: 0, height: 0 })
  const [dragging, setDragging] = useState(false)
  const [maximized, setMaximized] = useState(false)
  const [fullscreen, setFullscreen] = useState(false)
  const [controlsVisible, setControlsVisible] = useState(true)
  const [infoOpen, setInfoOpen] = useState(false)
  const [moreOpen, setMoreOpen] = useState(false)
  const [shortcutsOpen, setShortcutsOpen] = useState(false)
  const [exportOpen, setExportOpen] = useState(false)
  const [exportBusy, setExportBusy] = useState<ExportOperation | null>(null)
  const [copyingFrame, setCopyingFrame] = useState(false)
  const [frameContextMenu, setFrameContextMenu] = useState<FrameContextMenu | null>(null)
  const [printSession, setPrintSession] = useState<VideoPrintSession | null>(null)
  const [printOpening, setPrintOpening] = useState(false)
  const [toast, showToast] = useState<Toast | null>(null)
  const [loop, setLoop] = useState(false)
  const [adjacent, setAdjacent] = useState<AdjacentVideos | null>(null)
  const [subtitles, setSubtitles] = useState<{ name: string; url: string } | null>(null)
  const [subtitlesOn, setSubtitlesOn] = useState(true)
  const [mediaError, setMediaError] = useState<string | null>(null)

  const setToast = useCallback((text: string | null) => showToast(text ? { text } : null), [])

  const savePosition = useCallback(() => {
    const video = videoRef.current
    if (!video || !playingPath.current || video.readyState < HTMLMediaElement.HAVE_METADATA) return
    window.simpleVideo.savePosition({ path: playingPath.current, position: video.ended ? video.duration : video.currentTime, duration: video.duration })
  }, [])

  const closePrintDialog = useCallback(() => {
    setPrintSession((current) => {
      if (current) void window.simpleVideo.endPrint(current.sessionId).catch(() => {})
      return null
    })
  }, [])

  const refreshRecents = useCallback(async () => {
    try {
      setRecents(await window.simpleVideo.listRecents())
    } catch {
      setRecents([])
    }
  }, [])

  const adoptFile = useCallback((payload: VideoFilePayload) => {
    savePosition()
    playingPath.current = payload.path
    frameRef.current = null
    playWhenLoaded.current = false
    setSubtitles(null)
    setAdjacent(null)
    showToast(null)
    setLoading(true)
    setPlaying(false)
    setDuration(0)
    setResolution({ width: 0, height: 0 })
    setMediaError(null)
    setInfoOpen(false)
    setMoreOpen(false)
    setExportOpen(false)
    closePrintDialog()
    setFile(payload)
    setOpenGeneration((value) => value + 1)
    window.simpleVideo.setTitle(`${payload.name} — simple`)
    void refreshRecents()
  }, [closePrintDialog, refreshRecents, savePosition])

  const openPath = useCallback(async (filePath: string) => {
    const request = ++openRequestRef.current
    try {
      const payload = await window.simpleVideo.openPath(filePath)
      if (request !== openRequestRef.current) return false
      adoptFile(payload)
      return true
    } catch (error) {
      if (request !== openRequestRef.current) return false
      setLoading(false)
      setToast(errorMessage(error))
      return false
    }
  }, [adoptFile, setToast])

  const chooseFile = useCallback(async () => {
    const request = ++openRequestRef.current
    try {
      const payload = await window.simpleVideo.openFile()
      if (payload && request === openRequestRef.current) adoptFile(payload)
    } catch (error) {
      if (request !== openRequestRef.current) return
      setToast(errorMessage(error))
    }
  }, [adoptFile])

  const openAdjacent = useCallback(async (direction: 'previous' | 'next') => {
    const video = videoRef.current
    if (!file || !video) return
    try {
      const target = (await window.simpleVideo.adjacentVideos(file.path))[direction]
      if (videoRef.current !== video) return
      if (!target) {
        setToast(`This is the ${direction === 'next' ? 'last' : 'first'} video in its folder.`)
        return
      }
      const continues = !video.paused || video.ended
      if (await openPath(target)) playWhenLoaded.current = continues
    } catch (error) {
      setToast(errorMessage(error))
    }
  }, [file, openPath, setToast])

  const showSubtitles = useCallback((subtitle: SubtitleFile) => {
    const url = URL.createObjectURL(new Blob([toWebVtt(subtitle.text)], { type: 'text/vtt' }))
    setSubtitles({ name: subtitle.name, url })
    setSubtitlesOn(true)
    setToast(`Subtitles: ${subtitle.name}`)
  }, [setToast])

  const chooseSubtitles = useCallback(async () => {
    const video = videoRef.current
    if (!file || !video) return
    try {
      const subtitle = await window.simpleVideo.openSubtitles(file.path)
      if (subtitle && videoRef.current === video) showSubtitles(subtitle)
    } catch (error) {
      setToast(errorMessage(error))
    }
  }, [file, setToast, showSubtitles])

  const toggleSubtitles = useCallback(() => {
    if (subtitles) setSubtitlesOn((value) => !value)
    else void chooseSubtitles()
  }, [chooseSubtitles, subtitles])

  const openExportDialog = useCallback(() => {
    if (!file) return
    videoRef.current?.pause()
    setInfoOpen(false)
    setMoreOpen(false)
    setShortcutsOpen(false)
    setExportOpen(true)
  }, [file])

  const openPrintDialog = useCallback(async () => {
    const video = videoRef.current
    if (!file || !video || printOpeningRef.current) return
    video.pause()
    setInfoOpen(false)
    setMoreOpen(false)
    setShortcutsOpen(false)
    setExportOpen(false)
    if (video.readyState < HTMLMediaElement.HAVE_METADATA || !video.videoWidth || !video.videoHeight) {
      setToast('Wait for the current video frame to finish loading before printing.')
      return
    }
    if (video.videoWidth > 16_384 || video.videoHeight > 16_384 || video.videoWidth * video.videoHeight > 100_000_000) {
      setToast('This video frame is too large to print safely at its native resolution.')
      return
    }

    printOpeningRef.current = true
    setPrintOpening(true)
    const canvas = document.createElement('canvas')
    const intendedTime = video.currentTime
    try {
      await waitForPresentedFrame(video, intendedTime)
      if (videoRef.current !== video) return
      canvas.width = video.videoWidth
      canvas.height = video.videoHeight
      const context = canvas.getContext('2d', { alpha: false })
      if (!context) throw new Error('Frame printing is unavailable on this computer.')
      context.fillStyle = '#000'
      context.fillRect(0, 0, canvas.width, canvas.height)
      context.drawImage(video, 0, 0, canvas.width, canvas.height)
      const blob = await canvasBlob(canvas, 'image/png')
      if (videoRef.current !== video) return
      closePrintDialog()
      const session = await window.simpleVideo.startPrint({
        sourcePath: file.path,
        seconds: intendedTime,
        bytes: await blob.arrayBuffer(),
      })
      if (videoRef.current !== video) {
        await window.simpleVideo.endPrint(session.sessionId).catch(() => {})
        return
      }
      setPrintSession(session)
    } catch (error) {
      setToast(errorMessage(error))
    } finally {
      canvas.width = 1
      canvas.height = 1
      printOpeningRef.current = false
      setPrintOpening(false)
    }
  }, [closePrintDialog, file])

  const exportOriginalCopy = useCallback(async () => {
    if (!file || exportBusy) return
    setExportBusy('copy')
    try {
      const result = await window.simpleVideo.exportOriginalCopy(file.path)
      if (!result.canceled) {
        setExportOpen(false)
        setToast(`Exported ${result.name || 'video copy'}.`)
      }
    } catch (error) {
      setToast(errorMessage(error))
    } finally {
      setExportBusy(null)
    }
  }, [exportBusy, file])

  const exportCurrentFrame = useCallback(async (format: FrameFormat) => {
    const video = videoRef.current
    if (!file || !video || exportBusy) return
    video.pause()
    if (video.readyState < HTMLMediaElement.HAVE_METADATA || !video.videoWidth || !video.videoHeight) {
      setToast('Wait for the video frame to finish loading before exporting an image.')
      return
    }
    if (video.videoWidth > 16_384 || video.videoHeight > 16_384 || video.videoWidth * video.videoHeight > 100_000_000) {
      setToast('This frame is too large to export safely at its native resolution.')
      return
    }

    setExportBusy(format)
    const canvas = document.createElement('canvas')
    const intendedTime = video.currentTime
    try {
      await waitForPresentedFrame(video, intendedTime)
      if (videoRef.current !== video) return
      canvas.width = video.videoWidth
      canvas.height = video.videoHeight
      const context = canvas.getContext('2d', { alpha: format === 'png' })
      if (!context) throw new Error('Image export is unavailable on this computer.')
      if (format === 'jpeg') {
        context.fillStyle = '#000'
        context.fillRect(0, 0, canvas.width, canvas.height)
      }
      context.drawImage(video, 0, 0, canvas.width, canvas.height)
      const blob = await canvasBlob(canvas, format === 'png' ? 'image/png' : 'image/jpeg', format === 'jpeg' ? 0.92 : undefined)
      if (videoRef.current !== video) return
      const result = await window.simpleVideo.exportFrame({
        sourcePath: file.path,
        format,
        seconds: intendedTime,
        bytes: await blob.arrayBuffer(),
      })
      if (!result.canceled) {
        setExportOpen(false)
        setToast(`Exported ${result.name || `${format.toUpperCase()} frame`}.`)
      }
    } catch (error) {
      setToast(errorMessage(error))
    } finally {
      canvas.width = 1
      canvas.height = 1
      setExportBusy(null)
    }
  }, [exportBusy, file])

  const copyCurrentFrame = useCallback(async () => {
    const video = videoRef.current
    if (!file || !video || copyingFrame) return false
    video.pause()
    if (video.readyState < HTMLMediaElement.HAVE_METADATA || !video.videoWidth || !video.videoHeight) {
      setToast('Wait for the current video frame to finish loading before copying it.')
      return false
    }
    if (video.videoWidth > 16_384 || video.videoHeight > 16_384 || video.videoWidth * video.videoHeight > 100_000_000) {
      setToast('This video frame is too large to copy safely at its native resolution.')
      return false
    }
    setCopyingFrame(true)
    const canvas = document.createElement('canvas')
    const intendedTime = video.currentTime
    try {
      await waitForPresentedFrame(video, intendedTime)
      if (videoRef.current !== video) return false
      canvas.width = video.videoWidth
      canvas.height = video.videoHeight
      const context = canvas.getContext('2d', { alpha: false })
      if (!context) throw new Error('Frame copying is unavailable on this computer.')
      context.fillStyle = '#000'
      context.fillRect(0, 0, canvas.width, canvas.height)
      context.drawImage(video, 0, 0, canvas.width, canvas.height)
      const blob = await canvasBlob(canvas, 'image/png')
      if (videoRef.current !== video) return false
      await window.simpleVideo.copyFrame(await blob.arrayBuffer())
      setToast(`Copied frame at ${formatTime(intendedTime)}.`)
      return true
    } catch (error) {
      setToast(errorMessage(error))
      return false
    } finally {
      canvas.width = 1
      canvas.height = 1
      setCopyingFrame(false)
    }
  }, [copyingFrame, file])

  const togglePlay = useCallback(() => {
    const video = videoRef.current
    if (!video || !file) return
    if (video.paused) {
      void video.play().catch((error) => setToast(errorMessage(error)))
    } else {
      video.pause()
    }
  }, [file])

  const seekBy = useCallback((delta: number) => {
    const video = videoRef.current
    if (!video || !Number.isFinite(video.duration)) return
    video.currentTime = Math.max(0, Math.min(video.duration, video.currentTime + delta))
  }, [])

  const stepOneFrame = useCallback(async (direction: 1 | -1) => {
    const video = videoRef.current
    // While a step is still decoding, a repeating key adds nothing.
    if (!video || stepping.current || !Number.isFinite(video.duration)) return
    stepping.current = true
    video.pause()
    try {
      const seek = videoFrameSeek(video)
      let from = frameRef.current?.at === video.currentTime ? frameRef.current : null
      if (!from) {
        // Playback or a seek ended somewhere inside a frame: ask where that frame starts.
        const here = Math.min(video.currentTime + 0.00005, video.duration)
        from = { start: await seek(here) ?? here, gap: frameRef.current?.gap || 0, at: here }
      }
      const next = await stepFrame(seek, from, direction, video.duration)
      frameRef.current = videoRef.current === video ? { ...next, at: video.currentTime } : null
    } finally {
      stepping.current = false
    }
  }, [])

  const changeVolume = useCallback((nextVolume: number) => {
    const next = Math.max(0, Math.min(1, nextVolume))
    setVolume(next)
    if (next > 0) setMuted(false)
  }, [])

  const selectRate = useCallback((nextRate: number) => {
    const safeRate = PLAYBACK_RATES.reduce((best, candidate) => Math.abs(candidate - nextRate) < Math.abs(best - nextRate) ? candidate : best, 1)
    setRate(safeRate)
    if (videoRef.current) videoRef.current.playbackRate = safeRate
  }, [])

  // An open menu or panel belongs to the controls: they stay until it is closed.
  const controlsMayHide = playing && Boolean(file) && !moreOpen && !infoOpen && !frameContextMenu

  const hideControlsWhenIdle = useCallback(() => {
    if (hideControlsTimer.current) return
    const check = () => {
      hideControlsTimer.current = null
      const remaining = lastActivity.current + CONTROLS_IDLE_MS - performance.now()
      // Holding the seek bar still, or an open speed list, is not idleness.
      const inUse = Boolean(document.querySelector('.controls-panel:active, .rate-control select:focus'))
      if (remaining <= 0 && !inUse) setControlsVisible(false)
      else hideControlsTimer.current = setTimeout(check, Math.max(remaining, 400))
    }
    hideControlsTimer.current = setTimeout(check, CONTROLS_IDLE_MS)
  }, [])

  const revealControls = useCallback(() => {
    lastActivity.current = performance.now()
    setControlsVisible(true)
    if (controlsMayHide) hideControlsWhenIdle()
  }, [controlsMayHide, hideControlsWhenIdle])

  const handlePointerMove = (event: React.MouseEvent) => {
    // Chromium repeats the last position when the page changes under a resting pointer.
    if (event.clientX === lastPointer.current.x && event.clientY === lastPointer.current.y) return
    lastPointer.current = { x: event.clientX, y: event.clientY }
    if (ratePickedByPointer.current && event.target instanceof Element && !event.target.closest('.rate-control')) {
      ratePickedByPointer.current = false
      if (document.activeElement instanceof HTMLSelectElement) document.activeElement.blur()
    }
    revealControls()
  }

  useEffect(() => {
    void refreshRecents()
    const stopOpen = window.simpleVideo.onOpenExternal((filePath) => void openPath(filePath))
    const stopMaximized = window.simpleVideo.onMaximized(setMaximized)
    const stopFullscreen = window.simpleVideo.onFullscreen(setFullscreen)
    return () => {
      stopOpen()
      stopMaximized()
      stopFullscreen()
    }
  }, [openPath, refreshRecents])

  useEffect(() => {
    const video = videoRef.current
    if (!video) return
    video.volume = volume
    video.muted = muted
    video.playbackRate = rate
  }, [muted, rate, volume, file])

  useEffect(() => {
    revealControls()
    return () => {
      if (hideControlsTimer.current) clearTimeout(hideControlsTimer.current)
      hideControlsTimer.current = null
    }
  }, [revealControls])

  useEffect(() => {
    if (!toast) return
    const timer = setTimeout(() => showToast(null), toast.action ? 9000 : 4200)
    return () => clearTimeout(timer)
  }, [toast])

  useEffect(() => {
    if (!playing) return
    const timer = setInterval(savePosition, POSITION_SAVE_MS)
    return () => clearInterval(timer)
  }, [playing, savePosition])

  useEffect(() => {
    window.addEventListener('pagehide', savePosition)
    return () => window.removeEventListener('pagehide', savePosition)
  }, [savePosition])

  useEffect(() => {
    if (!file) return
    let current = true
    void window.simpleVideo.adjacentVideos(file.path).then((value) => { if (current) setAdjacent(value) }, () => {})
    return () => { current = false }
  }, [file])

  const subtitleUrl = subtitles?.url
  useEffect(() => subtitleUrl ? () => URL.revokeObjectURL(subtitleUrl) : undefined, [subtitleUrl])

  useEffect(() => {
    for (const track of videoRef.current?.textTracks || []) track.mode = subtitlesOn ? 'showing' : 'hidden'
  }, [subtitleUrl, subtitlesOn])

  const menuOpen = Boolean(frameContextMenu) || moreOpen
  const closeMenus = useCallback(() => {
    setFrameContextMenu(null)
    setMoreOpen(false)
  }, [])

  useEffect(() => {
    if (!menuOpen) return
    const previouslyFocused = document.activeElement
    const closeOutside = (event: PointerEvent) => {
      if (!(event.target instanceof Element) || !event.target.closest('.player-menu, .menu-anchor')) closeMenus()
    }
    document.addEventListener('pointerdown', closeOutside)
    window.addEventListener('blur', closeMenus)
    window.addEventListener('resize', closeMenus)
    const frame = window.requestAnimationFrame(() => menuRef.current?.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus())
    return () => {
      window.cancelAnimationFrame(frame)
      document.removeEventListener('pointerdown', closeOutside)
      window.removeEventListener('blur', closeMenus)
      window.removeEventListener('resize', closeMenus)
      if (previouslyFocused instanceof HTMLButtonElement && previouslyFocused.isConnected) previouslyFocused.focus()
    }
  }, [closeMenus, menuOpen])

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      const target = event.target instanceof HTMLElement ? event.target : null
      const key = event.key.toLowerCase()
      if (printSession) {
        const insidePrintDialog = Boolean(target?.closest('.video-print-dialog'))
        const dialogNavigation = insidePrintDialog && (event.key === 'Tab' || event.key === 'Enter' || event.code === 'Space' || target?.matches('input, select'))
        if (!dialogNavigation) event.preventDefault()
        return
      }
      if (printOpening) {
        event.preventDefault()
        return
      }
      if (menuOpen) {
        const buttons = [...menuRef.current?.querySelectorAll<HTMLButtonElement>('button:not(:disabled)') ?? []]
        const current = buttons.indexOf(document.activeElement as HTMLButtonElement)
        if (key === 'escape') {
          event.preventDefault()
          closeMenus()
          return
        }
        if (key === 'arrowdown' || key === 'arrowup' || key === 'home' || key === 'end' || key === 'tab') {
          event.preventDefault()
          const back = key === 'arrowup' || (key === 'tab' && event.shiftKey)
          const next = key === 'home' ? 0 : key === 'end' ? buttons.length - 1 : (current + (back ? -1 : 1) + buttons.length) % buttons.length
          buttons[current < 0 && back ? buttons.length - 1 : next]?.focus()
          return
        }
        if (key === 'enter' || event.code === 'Space') {
          if (!target?.closest('.player-menu')) event.preventDefault()
          return
        }
        if (key === 'shift' || key === 'control' || key === 'alt' || key === 'meta') return
        // Any shortcut shown in the menu works from inside it too.
        closeMenus()
      }
      if (key === 'escape' && exportOpen) {
        event.preventDefault()
        if (!exportBusy) setExportOpen(false)
        return
      }
      if (exportOpen) {
        const insideExportDialog = Boolean(target?.closest('.export-modal'))
        const dialogNavigation = insideExportDialog && (event.key === 'Tab' || event.key === 'Enter' || event.code === 'Space')
        if (!dialogNavigation) event.preventDefault()
        return
      }
      if (shortcutsOpen) {
        if (key === 'escape') setShortcutsOpen(false)
        else if (!target?.closest('.shortcuts-modal') || (event.ctrlKey || event.metaKey)) event.preventDefault()
        return
      }
      if ((event.ctrlKey || event.metaKey) && event.shiftKey && key === 'e') {
        if (file) {
          event.preventDefault()
          openExportDialog()
        }
        return
      }
      if ((event.ctrlKey || event.metaKey) && key === 'p') {
        if (file) {
          event.preventDefault()
          void openPrintDialog()
        }
        return
      }
      if ((event.ctrlKey || event.metaKey) && key === 'o') {
        event.preventDefault()
        void chooseFile()
        return
      }
      const nativeTextSelected = Boolean(window.getSelection()?.toString().trim())
      if ((event.ctrlKey || event.metaKey) && key === 'c' && file && !nativeTextSelected && !target?.closest('input:not([type="range"]), textarea')) {
        event.preventDefault()
        void copyCurrentFrame()
        return
      }
      if (key === 'escape' && fullscreen) {
        event.preventDefault()
        window.simpleVideo.exitFullscreen()
        return
      }
      // Text fields keep their keys and the speed list its own navigation. Sliders do not:
      // after a click on the seek bar the arrow keys still have to seek by 5 seconds.
      if (target?.closest('input:not([type="range"]), textarea')) return
      if (target?.closest('select') && !/^[a-z,<>?]$/.test(key)) return
      if (event.ctrlKey || event.metaKey || event.altKey) return
      if (target?.closest('button') && (event.code === 'Space' || key === 'enter')) return
      if (event.key === '?' || (event.key === '/' && event.shiftKey)) {
        event.preventDefault()
        setShortcutsOpen(true)
        return
      }
      if (!file) return
      if (key === 'i') {
        setInfoOpen((value) => !value)
        return
      }
      if (key === 'tab') revealControls()
      if (event.code === 'Space' || key === 'k') {
        event.preventDefault()
        togglePlay()
      } else if (key === 'arrowleft') {
        event.preventDefault()
        seekBy(-5)
        revealControls()
      } else if (key === 'arrowright') {
        event.preventDefault()
        seekBy(5)
        revealControls()
      } else if (key === 'j') {
        seekBy(-10)
        revealControls()
      } else if (key === 'l') {
        seekBy(10)
        revealControls()
      } else if (key === 'arrowup') {
        event.preventDefault()
        changeVolume(volume + 0.05)
        revealControls()
      } else if (key === 'arrowdown') {
        event.preventDefault()
        changeVolume(volume - 0.05)
        revealControls()
      } else if (key === ',' || key === '.') {
        event.preventDefault()
        void stepOneFrame(key === '.' ? 1 : -1)
        revealControls()
      } else if (key === 'n') {
        void openAdjacent('next')
      } else if (key === 'p') {
        void openAdjacent('previous')
      } else if (key === 'r') {
        setLoop((value) => !value)
        setToast(loop ? 'Loop is off.' : 'Loop is on.')
      } else if (key === 'c') {
        toggleSubtitles()
      } else if (key === 'm') {
        setMuted((value) => !value)
      } else if (key === 'f') {
        window.simpleVideo.toggleFullscreen()
      } else if (key === 'home') {
        event.preventDefault()
        if (videoRef.current) videoRef.current.currentTime = 0
      } else if (key === 'end') {
        event.preventDefault()
        if (videoRef.current && Number.isFinite(videoRef.current.duration)) videoRef.current.currentTime = videoRef.current.duration
      } else if (key === '[') {
        selectRate(rate - 0.25)
      } else if (key === ']') {
        selectRate(rate + 0.25)
      }
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [changeVolume, chooseFile, closeMenus, closePrintDialog, copyCurrentFrame, exportBusy, exportOpen, file, fullscreen, loop, menuOpen, openAdjacent, openExportDialog, openPrintDialog, printOpening, printSession, rate, revealControls, seekBy, selectRate, setToast, shortcutsOpen, stepOneFrame, togglePlay, toggleSubtitles, volume])

  /** A click on a player button must not leave Space bound to that button; Tab still focuses it. */
  const keepKeyboardOnPlayer = (event: React.MouseEvent) => {
    if (event.target instanceof Element && event.target.closest('button')) event.preventDefault()
  }

  const handleDragEnter = (event: DragEvent) => {
    event.preventDefault()
    dragDepth.current += 1
    setDragging(true)
  }

  const handleDragLeave = (event: DragEvent) => {
    event.preventDefault()
    dragDepth.current = Math.max(0, dragDepth.current - 1)
    if (!dragDepth.current) setDragging(false)
  }

  const handleDrop = async (event: DragEvent) => {
    event.preventDefault()
    dragDepth.current = 0
    setDragging(false)
    const paths = Array.from(event.dataTransfer.files)
      .map((item) => window.simpleVideo.pathForFile(item))
      .filter((item): item is string => Boolean(item))
    const videos = paths.filter((item) => hasExtension(item, SUPPORTED_EXTENSIONS))
    const subtitlePath = paths.find((item) => hasExtension(item, SUBTITLE_EXTENSIONS))
    if (!videos.length && !(subtitlePath && file)) {
      setToast(subtitlePath ? 'Open a video first, then drop its subtitles.' : 'Drop a supported video or subtitle file here.')
      return
    }
    if (videos.length && !await openPath(videos[0])) return
    if (subtitlePath) {
      try {
        showSubtitles(await window.simpleVideo.openSubtitlePath(subtitlePath))
      } catch (error) {
        setToast(errorMessage(error))
      }
    }
    if (videos.length > 1) {
      const results = await Promise.allSettled(videos.slice(1).map((item) => window.simpleVideo.openInNewWindow(item)))
      if (results.some((result) => result.status === 'rejected')) {
        setToast('One or more additional videos could not be opened.')
      }
    }
  }

  const removeRecent = async (event: React.MouseEvent, filePath: string) => {
    event.stopPropagation()
    try {
      setRecents(await window.simpleVideo.removeRecent(filePath))
    } catch (error) {
      setToast(errorMessage(error))
    }
  }

  const clearCurrent = () => {
    videoRef.current?.pause()
    savePosition()
    playingPath.current = null
    setSubtitles(null)
    setAdjacent(null)
    showToast(null)
    if (fullscreen) window.simpleVideo.exitFullscreen()
    setFile(null)
    setPlaying(false)
    setDuration(0)
    setMediaError(null)
    setMoreOpen(false)
    setInfoOpen(false)
    setExportOpen(false)
    closePrintDialog()
    window.simpleVideo.setTitle('simple')
    void refreshRecents()
  }

  const volumeIcon = muted || volume === 0 ? <VolumeX /> : volume < 0.55 ? <Volume1 /> : <Volume2 />
  const volumeProgress = muted ? 0 : volume * 100

  return (
    <main
      className={`app-shell${file ? ' dark' : ''}${fullscreen ? ' is-fullscreen' : ''}`}
      onDragEnter={handleDragEnter}
      onDragOver={(event) => event.preventDefault()}
      onDragLeave={handleDragLeave}
      onDrop={(event) => void handleDrop(event)}
    >
      {!fullscreen && (
        <header className="titlebar">
          <div className="title-identity">
            <img className="app-mark" src={brandIcon} alt="" />
            <span className="app-name">simple</span>
            {file && <><span className="title-divider">/</span><span className="document-title" title={file.path}>{file.name}</span></>}
          </div>
          <div className="title-actions">
            <button type="button" onClick={() => void chooseFile()} title="Open video (Ctrl+O)" aria-label="Open video"><FolderOpen /></button>
            <button type="button" onClick={() => window.simpleVideo.newWindow()} title="New window" aria-label="New window"><Plus /></button>
          </div>
          <div className="window-actions">
            <button type="button" onClick={() => window.simpleVideo.minimize()} aria-label="Minimize"><Minus /></button>
            <button type="button" onClick={() => window.simpleVideo.toggleMaximize()} aria-label={maximized ? 'Restore' : 'Maximize'}>{maximized ? <Copy /> : <Square />}</button>
            <button className="close-button" type="button" onClick={() => window.simpleVideo.close()} aria-label="Close"><X /></button>
          </div>
        </header>
      )}

      <section className="workspace">
        {!file ? (
          <Welcome
            recents={recents}
            onOpen={() => void chooseFile()}
            onOpenRecent={(filePath) => void openPath(filePath)}
            onRemoveRecent={removeRecent}
            onClearRecents={async () => {
              try {
                setRecents(await window.simpleVideo.clearRecents())
              } catch (error) {
                setToast(errorMessage(error))
              }
            }}
            onShowShortcuts={() => setShortcutsOpen(true)}
          />
        ) : (
          <div className={`player-shell${controlsVisible ? '' : ' controls-hidden'}`} onMouseDown={keepKeyboardOnPlayer} onMouseMove={handlePointerMove} onMouseLeave={() => controlsMayHide && setControlsVisible(false)}>
            <div
              className="video-stage"
              onDoubleClick={() => window.simpleVideo.toggleFullscreen()}
              onContextMenu={(event) => {
                if (event.target instanceof Element && event.target.closest('.player-menu')) return
                event.preventDefault()
                setInfoOpen(false)
                setMoreOpen(false)
                setFrameContextMenu({
                  x: Math.max(8, Math.min(event.clientX, window.innerWidth - 248)),
                  y: Math.max(8, Math.min(event.clientY, window.innerHeight - 196)),
                })
              }}
            >
              <video
                key={openGeneration}
                ref={videoRef}
                className={`video-element fit-${fit}`}
                src={file.url}
                loop={loop}
                preload="metadata"
                playsInline
                onClick={togglePlay}
                onLoadStart={() => setLoading(true)}
                onLoadedMetadata={(event) => {
                  const video = event.currentTarget
                  setDuration(Number.isFinite(video.duration) ? video.duration : 0)
                  setResolution({ width: video.videoWidth, height: video.videoHeight })
                  setMediaError(null)
                  setLoading(false)
                  if (file.resumeAt && file.resumeAt < video.duration) {
                    video.currentTime = file.resumeAt
                    showToast({
                      text: `Resumed at ${formatTime(file.resumeAt)}.`,
                      action: { label: 'Start over', run: () => { video.currentTime = 0 } },
                    })
                  }
                  if (playWhenLoaded.current) void video.play().catch(() => {})
                  playWhenLoaded.current = false
                }}
                onCanPlay={() => setLoading(false)}
                onDurationChange={(event) => setDuration(Number.isFinite(event.currentTarget.duration) ? event.currentTarget.duration : 0)}
                onPlay={() => setPlaying(true)}
                onPause={() => { setPlaying(false); savePosition() }}
                onEnded={() => { setPlaying(false); savePosition() }}
                onError={(event) => {
                  const video = event.currentTarget
                  const code = video.error?.code
                  void (async () => {
                    let message = playbackErrorMessage(code)
                    // Chromium reports a file that has gone missing with the same code as an
                    // unsupported codec, so ask the main process whether it can still read the file.
                    if (code !== 1 && code !== 2 && code !== 3) {
                      const readable = await window.simpleVideo.isReadable(file.path).catch(() => true)
                      if (!readable) message = FILE_UNREADABLE_MESSAGE
                    }
                    if (videoRef.current !== video) return
                    setLoading(false)
                    setMediaError(message)
                  })()
                }}
              >
                {subtitles && (
                  <track
                    key={subtitles.url}
                    kind="subtitles"
                    label={subtitles.name}
                    src={subtitles.url}
                    default
                    onError={() => { setSubtitles(null); setToast('These subtitles could not be read.') }}
                  />
                )}
              </video>
              {frameContextMenu && (
                <div ref={menuRef} className="video-context-menu player-menu ui-menu" role="menu" aria-label="Video frame menu" style={{ left: frameContextMenu.x, top: frameContextMenu.y }}>
                  <button className="ui-menu-item" role="menuitem" disabled={copyingFrame || loading || Boolean(mediaError)} onClick={() => { closeMenus(); void copyCurrentFrame() }}><Copy /><span>{copyingFrame ? 'Copying frame…' : 'Copy current frame'}</span><kbd className="ui-kbd">Ctrl C</kbd></button>
                  <div className="ui-separator" role="separator" />
                  <button className="ui-menu-item" role="menuitem" onClick={() => { closeMenus(); togglePlay() }}>{playing ? <Pause /> : <Play />}<span>{playing ? 'Pause' : 'Play'}</span><kbd className="ui-kbd">Space</kbd></button>
                  <button className="ui-menu-item" role="menuitem" onClick={() => { closeMenus(); setMuted((value) => !value) }}>{muted ? <Volume2 /> : <VolumeX />}<span>{muted ? 'Unmute' : 'Mute'}</span><kbd className="ui-kbd">M</kbd></button>
                  <div className="ui-separator" role="separator" />
                  <button className="ui-menu-item" role="menuitem" onClick={() => { closeMenus(); openExportDialog() }}><Download /><span>Export As</span><kbd className="ui-kbd">Ctrl Shift E</kbd></button>
                  <button className="ui-menu-item" role="menuitem" disabled={printOpening} onClick={() => { closeMenus(); void openPrintDialog() }}><Printer /><span>Print current frame</span><kbd className="ui-kbd">Ctrl P</kbd></button>
                </div>
              )}
              {loading && (
                <div className="loading-indicator" role="status">Opening video…</div>
              )}
              {mediaError && (
                <div className="media-error" role="alert">
                  <CircleAlert />
                  <strong>Couldn’t play this video</strong>
                  <span>{mediaError}</span>
                  <button className="ui-button" type="button" onClick={() => void chooseFile()}>Open another video</button>
                </div>
              )}
              {!playing && !loading && !mediaError && (
                <button className="center-play" type="button" onClick={togglePlay} aria-label="Play video"><Play /></button>
              )}
            </div>

            {infoOpen && (
              <aside className="info-panel ui-popover" aria-label="Video information">
                <div className="info-heading"><h2 title={file.name}>{file.name}</h2><button className="ui-button ghost icon sm" type="button" aria-label="Close video information" onClick={() => setInfoOpen(false)}><X /></button></div>
                <dl>
                  <div><dt>Duration</dt><dd>{formatTime(duration)}</dd></div>
                  <div><dt>Resolution</dt><dd>{resolution.width ? `${resolution.width} × ${resolution.height}` : 'Reading…'}</dd></div>
                  <div><dt>File size</dt><dd>{formatBytes(file.size)}</dd></div>
                  <div><dt>Format</dt><dd>{file.extension}</dd></div>
                  <div><dt>Modified</dt><dd>{new Date(file.modifiedAt).toLocaleString()}</dd></div>
                </dl>
                <button className="ui-button outline sm" type="button" onClick={() => window.simpleVideo.revealFile(file.path)}><FolderOpen /> Show in folder</button>
              </aside>
            )}

            <div className="controls-panel">
              <Timeline key={openGeneration} videoRef={videoRef} active={controlsVisible} />
              <div className="control-row">
                <button className="play-button" type="button" onClick={togglePlay} aria-label={playing ? 'Pause' : 'Play'}>{playing ? <Pause /> : <Play />}</button>
                {adjacent && adjacent.total > 1 && (
                  <>
                    <button type="button" disabled={!adjacent.previous} onClick={() => void openAdjacent('previous')} aria-label="Previous video in folder" title="Previous video in folder (P)"><SkipBack /></button>
                    <button type="button" disabled={!adjacent.next} onClick={() => void openAdjacent('next')} aria-label="Next video in folder" title="Next video in folder (N)"><SkipForward /></button>
                  </>
                )}
                <button type="button" onClick={() => setMuted((value) => !value)} aria-label={muted ? 'Unmute' : 'Mute'}>{volumeIcon}</button>
                <input
                  className="volume-range"
                  style={{ '--progress': `${volumeProgress}%` } as CSSProperties}
                  type="range"
                  min="0"
                  max="1"
                  step="0.01"
                  value={volume}
                  aria-label="Volume"
                  onChange={(event) => changeVolume(Number(event.target.value))}
                />
                <span className="control-spacer" />
                <label className="rate-control" title="Playback speed ([ and ])"><select
                  aria-label="Playback speed"
                  value={rate}
                  onPointerDown={() => { ratePickedByPointer.current = true }}
                  onKeyDown={() => { ratePickedByPointer.current = false }}
                  onChange={(event) => {
                    selectRate(Number(event.target.value))
                    if (ratePickedByPointer.current) event.currentTarget.blur()
                  }}
                >{PLAYBACK_RATES.map((value) => <option key={value} value={value}>{value}×</option>)}</select></label>
                {subtitles && <button type="button" aria-pressed={subtitlesOn} aria-label="Subtitles" title={`Subtitles: ${subtitles.name} (C)`} onClick={toggleSubtitles}><Captions /></button>}
                <div className="menu-anchor">
                  <button type="button" aria-haspopup="menu" aria-expanded={moreOpen} aria-label="More" title="More" onClick={() => { setMoreOpen((value) => !value); setInfoOpen(false) }}><MoreHorizontal /></button>
                  {moreOpen && (
                    <div ref={menuRef} className="compact-menu player-menu ui-menu" role="menu" aria-label="More">
                      <button className="ui-menu-item" role="menuitem" type="button" onClick={() => { closeMenus(); void chooseFile() }}><FolderOpen /><span>Open another video…</span><kbd className="ui-kbd">Ctrl O</kbd></button>
                      <button className="ui-menu-item" role="menuitem" type="button" onClick={() => { closeMenus(); void chooseSubtitles() }}><Captions /><span>Load subtitles…</span>{!subtitles && <kbd className="ui-kbd">C</kbd>}</button>
                      <div className="ui-separator" role="separator" />
                      <div className="fit-row"><span>Picture</span><span className="ui-tabs" role="group" aria-label="Picture size">
                        {FIT_MODES.map(([mode, label]) => <button key={mode} className={`ui-tab${fit === mode ? ' active' : ''}`} role="menuitemradio" aria-checked={fit === mode} type="button" onClick={() => setFit(mode)}>{label}</button>)}
                      </span></div>
                      <button className="ui-menu-item" role="menuitemcheckbox" aria-checked={loop} type="button" onClick={() => { closeMenus(); setLoop(!loop) }}>{loop ? <Check /> : <Repeat />}<span>Loop</span><kbd className="ui-kbd">R</kbd></button>
                      <div className="ui-separator" role="separator" />
                      <button className="ui-menu-item" role="menuitem" type="button" onClick={() => { closeMenus(); openExportDialog() }}><Download /><span>Export As</span><kbd className="ui-kbd">Ctrl Shift E</kbd></button>
                      <button className="ui-menu-item" role="menuitem" type="button" disabled={printOpening} onClick={() => { closeMenus(); void openPrintDialog() }}><Printer /><span>Print current frame</span><kbd className="ui-kbd">Ctrl P</kbd></button>
                      <div className="ui-separator" role="separator" />
                      <button className="ui-menu-item" role="menuitem" type="button" onClick={() => { closeMenus(); setInfoOpen(true) }}><Info /><span>Video information</span><kbd className="ui-kbd">I</kbd></button>
                      <button className="ui-menu-item" role="menuitem" type="button" onClick={() => { closeMenus(); void window.simpleVideo.openInNewWindow(file.path) }}><Plus /><span>Open in new window</span></button>
                      <button className="ui-menu-item" role="menuitem" type="button" onClick={() => { closeMenus(); void window.simpleVideo.revealFile(file.path) }}><FileVideo2 /><span>Show in folder</span></button>
                      <button className="ui-menu-item" role="menuitem" type="button" onClick={() => { closeMenus(); setShortcutsOpen(true) }}><Keyboard /><span>Keyboard shortcuts</span><kbd className="ui-kbd">?</kbd></button>
                      <div className="ui-separator" role="separator" />
                      <button className="ui-menu-item" role="menuitem" type="button" onClick={clearCurrent}><X /><span>Close video</span></button>
                    </div>
                  )}
                </div>
                <button type="button" onClick={() => window.simpleVideo.toggleFullscreen()} aria-label={fullscreen ? 'Leave fullscreen' : 'Fullscreen'} title={fullscreen ? 'Leave fullscreen (F or Esc)' : 'Fullscreen (F)'}>{fullscreen ? <Minimize /> : <Maximize />}</button>
              </div>
            </div>
          </div>
        )}

        {dragging && (
          <div className="drop-overlay">
            <div><FileVideo2 /><strong>Drop to open</strong><span>Videos, or SRT and VTT subtitles for the open one. More videos open in their own windows.</span></div>
          </div>
        )}
      </section>

      {file && exportOpen && (
        <ExportDialog
          file={file}
          seconds={videoRef.current?.currentTime ?? 0}
          resolution={resolution}
          frameReady={!loading && !mediaError && resolution.width > 0 && resolution.height > 0}
          busy={exportBusy}
          onExportFrame={(format) => void exportCurrentFrame(format)}
          onExportCopy={() => void exportOriginalCopy()}
          onClose={() => { if (!exportBusy) setExportOpen(false) }}
        />
      )}
      {file && printSession && <PrintDialog session={printSession} onClose={closePrintDialog} />}
      {shortcutsOpen && <Shortcuts onClose={() => setShortcutsOpen(false)} />}
      {toast && <div className={`toast ui-popover${file ? ' above-controls' : ''}`} role="status"><span>{toast.text}</span>{toast.action && <button className="ui-button outline sm" type="button" onClick={() => { toast.action?.run(); showToast(null) }}>{toast.action.label}</button>}<button className="ui-button ghost icon sm" type="button" aria-label="Dismiss" onClick={() => showToast(null)}><X /></button></div>}
    </main>
  )
}

interface WelcomeProps {
  recents: RecentVideo[]
  onOpen: () => void
  onOpenRecent: (filePath: string) => void
  onRemoveRecent: (event: React.MouseEvent, filePath: string) => void
  onClearRecents: () => void
  onShowShortcuts: () => void
}

interface ExportDialogProps {
  file: VideoFilePayload
  seconds: number
  resolution: { width: number; height: number }
  frameReady: boolean
  busy: ExportOperation | null
  onExportFrame: (format: FrameFormat) => void
  onExportCopy: () => void
  onClose: () => void
}

function ExportDialog({ file, seconds, resolution, frameReady, busy, onExportFrame, onExportCopy, onClose }: ExportDialogProps) {
  const resolutionLabel = resolution.width ? `${resolution.width} × ${resolution.height}` : 'Not decoded yet'
  const dialogRef = useRef<HTMLElement>(null)

  useEffect(() => {
    const previouslyFocused = document.activeElement instanceof HTMLElement ? document.activeElement : null
    dialogRef.current?.querySelector<HTMLElement>('.export-options button:not(:disabled)')?.focus()
    return () => {
      if (previouslyFocused?.isConnected) previouslyFocused.focus()
    }
  }, [])

  const trapFocus = (event: React.KeyboardEvent<HTMLElement>) => {
    if (event.key !== 'Tab') return
    const focusable = [...(dialogRef.current?.querySelectorAll<HTMLElement>('button:not(:disabled)') ?? [])]
      .filter((element) => element.getClientRects().length > 0)
    if (!focusable.length) {
      event.preventDefault()
      dialogRef.current?.focus()
      return
    }
    const first = focusable[0]
    const last = focusable[focusable.length - 1]
    if (event.shiftKey && document.activeElement === first) {
      event.preventDefault()
      last.focus()
    } else if (!event.shiftKey && document.activeElement === last) {
      event.preventDefault()
      first.focus()
    }
  }

  return (
    <div className="modal-backdrop ui-overlay" onMouseDown={(event) => event.currentTarget === event.target && !busy && onClose()}>
      <section ref={dialogRef} className="export-modal ui-dialog" role="dialog" aria-modal="true" aria-labelledby="export-title" aria-describedby="export-description" tabIndex={-1} onKeyDown={trapFocus}>
        <div className="modal-heading">
          <div>
            <h2 id="export-title">Export As</h2>
            <p id="export-description">Save the current frame as a picture, or an unchanged copy of the video.</p>
          </div>
          <button className="ui-button ghost icon sm" type="button" onClick={onClose} disabled={Boolean(busy)} aria-label="Close Export As"><X /></button>
        </div>

        <div className="export-source">
          <FileVideo2 />
          <span><strong>{file.name}</strong><small>Frame at {formatTime(seconds)} · {resolutionLabel}</small></span>
        </div>

        <div className="export-options">
          <button type="button" onClick={() => onExportFrame('png')} disabled={!frameReady || Boolean(busy)}>
            <ImageIcon />
            <span className="export-option-copy"><strong>PNG image</strong><small>Current frame at native resolution · lossless</small></span>
            <span className="ui-badge">{busy === 'png' ? 'Saving…' : '.PNG'}</span>
          </button>
          <button type="button" onClick={() => onExportFrame('jpeg')} disabled={!frameReady || Boolean(busy)}>
            <ImageIcon />
            <span className="export-option-copy"><strong>JPEG image</strong><small>Current frame at native resolution · smaller file</small></span>
            <span className="ui-badge">{busy === 'jpeg' ? 'Saving…' : '.JPG'}</span>
          </button>
          <button type="button" onClick={onExportCopy} disabled={Boolean(busy)}>
            <Copy />
            <span className="export-option-copy"><strong>Original video copy</strong><small>Copies every byte without changing quality or format</small></span>
            <span className="ui-badge">{busy === 'copy' ? 'Copying…' : `.${file.extension}`}</span>
          </button>
        </div>

        {!frameReady && <p className="export-status" role="status">PNG and JPEG become available after a frame has decoded.</p>}
        <p className="export-limitation">Changing the video or audio format is not possible here. Your original is never modified.</p>
      </section>
    </div>
  )
}

function Welcome({ recents, onOpen, onOpenRecent, onRemoveRecent, onClearRecents, onShowShortcuts }: WelcomeProps) {
  return (
    <div className="welcome">
      <div className="welcome-content">
        <h1>Videos</h1>
        <p className="welcome-lead">Open a video, or drop one anywhere in this window. MP4, M4V, WebM, OGV, MOV and MKV play right from this computer.</p>
        <div className="start-actions">
          <button className="ui-button" type="button" onClick={onOpen}><FolderOpen /> Open a video</button>
          <button className="ui-button ghost" type="button" onClick={onShowShortcuts}><Keyboard /> Keyboard shortcuts</button>
        </div>
        <section className="welcome-section">
          <div className="section-heading"><h2>Recent</h2>{recents.length > 0 && <button className="ui-button ghost sm" type="button" onClick={onClearRecents}>Clear list</button>}</div>
          {recents.length ? (
            <ul className="recent-list ui-card">
              {recents.map((item) => (
                <li key={item.path}>
                  <button className="recent-row" type="button" onClick={() => onOpenRecent(item.path)}>
                    <FileVideo2 />
                    <span className="recent-copy"><strong>{item.name}</strong><small>{item.position ? `Stopped at ${formatTime(item.position)} · ` : ''}{item.path.slice(0, -item.name.length - 1) || item.path}</small></span>
                    <time>{friendlyDate(item.openedAt)}</time>
                  </button>
                  <button className="remove-recent ui-button ghost icon sm" type="button" title="Remove from recent videos" aria-label={`Remove ${item.name} from recent videos`} onClick={(event) => onRemoveRecent(event, item.path)}><X /></button>
                </li>
              ))}
            </ul>
          ) : <p className="empty-recents ui-card">Videos you open appear here.</p>}
        </section>
      </div>
    </div>
  )
}

function Shortcuts({ onClose }: { onClose: () => void }) {
  const closeRef = useRef<HTMLButtonElement>(null)
  useEffect(() => closeRef.current?.focus(), [])
  const rows = [
    ['Play or pause', 'Space / K'],
    ['Seek 5 seconds', '← / →'],
    ['Seek 10 seconds', 'J / L'],
    ['Volume', '↑ / ↓'],
    ['Mute', 'M'],
    ['One frame back / forward', ', / .'],
    ['Playback speed', '[ / ]'],
    ['Beginning / end', 'Home / End'],
    ['Loop', 'R'],
    ['Subtitles on or off', 'C'],
    ['Video information', 'I'],
    ['Previous / next in folder', 'P / N'],
    ['Fullscreen', 'F'],
    ['Copy current frame', 'Ctrl C'],
    ['Open video', 'Ctrl O'],
    ['Export As', 'Ctrl Shift E'],
    ['Print current frame', 'Ctrl P'],
    ['This list', '?'],
  ]
  return (
    <div className="modal-backdrop ui-overlay" onMouseDown={(event) => event.currentTarget === event.target && onClose()}>
      <section className="shortcuts-modal ui-dialog" role="dialog" aria-modal="true" aria-labelledby="shortcuts-title">
        <div className="modal-heading"><h2 id="shortcuts-title">Keyboard shortcuts</h2><button className="ui-button ghost icon sm" type="button" aria-label="Close keyboard shortcuts" onClick={onClose} ref={closeRef}><X /></button></div>
        <div className="shortcut-list">{rows.map(([action, keys]) => <div key={action}><span>{action}</span><kbd>{keys}</kbd></div>)}</div>
      </section>
    </div>
  )
}

export default App
