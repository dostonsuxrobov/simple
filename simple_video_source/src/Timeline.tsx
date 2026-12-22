import { useEffect, useRef, type RefObject } from 'react'
import { formatTime } from './format'

interface TimelineProps {
  videoRef: RefObject<HTMLVideoElement>
  /** False while the controls are hidden: then nothing here is updated or repainted. */
  active: boolean
}

/**
 * The seek bar and both times, the only parts of the window that change while a
 * video plays. They follow the video element directly, so playback never
 * renders the rest of the app. Mount it with a new key for every video element.
 */
export function Timeline({ videoRef, active }: TimelineProps) {
  const rangeRef = useRef<HTMLInputElement>(null)
  const elapsedRef = useRef<HTMLSpanElement>(null)
  const durationRef = useRef<HTMLSpanElement>(null)
  /** Where the user dragged to while the previous seek was still decoding. */
  const pendingSeek = useRef<number | null>(null)

  const paint = (seconds: number) => {
    const range = rangeRef.current
    const video = videoRef.current
    if (!range || !video) return
    const duration = Number.isFinite(video.duration) ? video.duration : 0
    const elapsed = formatTime(seconds)
    if (Number(range.max) !== (duration || 1)) range.max = String(duration || 1)
    range.value = String(Math.min(seconds, duration))
    range.style.setProperty('--progress', `${duration ? Math.min(100, (seconds / duration) * 100) : 0}%`)
    if (elapsedRef.current && elapsedRef.current.textContent !== elapsed) {
      elapsedRef.current.textContent = elapsed
      range.setAttribute('aria-valuetext', `${elapsed} of ${formatTime(duration)}`)
    }
    if (durationRef.current && durationRef.current.textContent !== formatTime(duration)) durationRef.current.textContent = formatTime(duration)
  }

  useEffect(() => {
    const video = videoRef.current
    if (!video) return
    const follow = () => {
      if (!document.hidden && pendingSeek.current === null) paint(video.currentTime)
    }
    const seeked = () => {
      const target = pendingSeek.current
      pendingSeek.current = null
      if (target !== null) video.currentTime = target
      else if (active) follow()
    }
    // A drag that was still catching up has to finish even if the controls are gone by then.
    video.addEventListener('seeked', seeked)
    const events = ['timeupdate', 'seeking', 'durationchange', 'loadedmetadata'] as const
    if (active) {
      follow()
      for (const name of events) video.addEventListener(name, follow)
      document.addEventListener('visibilitychange', follow)
    }
    return () => {
      video.removeEventListener('seeked', seeked)
      for (const name of events) video.removeEventListener(name, follow)
      document.removeEventListener('visibilitychange', follow)
    }
  }, [active, videoRef])

  return (
    <div className="timeline">
      <span ref={elapsedRef} className="time-elapsed">0:00</span>
      <input
        ref={rangeRef}
        className="seek-range"
        type="range"
        min="0"
        max="1"
        step="0.01"
        defaultValue="0"
        aria-label="Video position"
        onInput={(event) => {
          const video = videoRef.current
          const target = Number(event.currentTarget.value)
          if (!video) return
          // One seek at a time: a fast drag jumps to where the pointer is now instead of
          // decoding every position it passed.
          if (video.seeking) pendingSeek.current = target
          else video.currentTime = target
          paint(target)
        }}
      />
      <span ref={durationRef} className="time-duration">0:00</span>
    </div>
  )
}
