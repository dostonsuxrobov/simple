/** Seeks and answers with the start time of the frame then shown, or null when the player does not say. */
export type FrameSeek = (seconds: number) => Promise<number | null>

export interface FramePosition {
  /** Where the shown frame starts. */
  start: number
  /** The shortest distance between two frames seen so far; 0 while unknown. */
  gap: number
}

/** Far enough inside a frame to survive container timestamps rounded to a millisecond. */
const INSIDE_FRAME = 0.0008
const SHORTEST_FRAME = 1 / 125
/** A still picture in the video can last this long before the next frame. */
const LONGEST_SEARCH = 2

/**
 * Moves exactly one frame. Containers do not tell the page their frame rate and
 * it may vary, so the next frame is found by looking, not by calculating:
 * backwards is just before the start of this one, forwards is the first later
 * position that shows a frame with another start time.
 */
export async function stepFrame(seek: FrameSeek, from: FramePosition, direction: 1 | -1, duration: number): Promise<FramePosition> {
  const learn = (start: number) => {
    const distance = Math.abs(start - from.start)
    return { start, gap: from.gap ? Math.min(from.gap, distance) : distance }
  }
  if (direction < 0) {
    if (from.start <= INSIDE_FRAME) return from
    const start = await seek(Math.max(0, from.start - INSIDE_FRAME))
    return start === null || start >= from.start ? from : learn(start)
  }
  const later = (start: number | null): start is number => start !== null && start > from.start + 0.0001
  const shortest = from.gap || SHORTEST_FRAME
  const end = Math.min(duration - INSIDE_FRAME, from.start + LONGEST_SEARCH)
  let step = shortest
  let probes = 0
  for (let target = from.start; target < end;) {
    target = Math.min(target + step, end)
    const start = await seek(Math.min(target + INSIDE_FRAME, end))
    probes += 1
    if (later(start)) {
      if (probes === 1) return learn(start)
      // The search may have passed the first frame after this one: walk back to it.
      let first = start
      for (;;) {
        const earlier = await seek(first - INSIDE_FRAME)
        if (!later(earlier) || earlier >= first) break
        first = earlier
      }
      await seek(first + INSIDE_FRAME)
      return learn(first)
    }
    if (target - from.start > step * 8) step *= 2
  }
  return from
}

/** `FrameSeek` for a video element: waits until the frame at that position is on screen. */
export function videoFrameSeek(video: HTMLVideoElement): FrameSeek {
  return (seconds) => new Promise((resolve) => {
    let timer: ReturnType<typeof setTimeout> | undefined
    const finish = (start: number | null) => {
      clearTimeout(timer)
      video.cancelVideoFrameCallback(callback)
      video.removeEventListener('seeked', seeked)
      resolve(start)
    }
    // Normally the frame arrives within a few milliseconds of 'seeked'.
    const seeked = () => { clearTimeout(timer); timer = setTimeout(() => finish(null), 250) }
    const presented = (_now: number, frame: VideoFrameCallbackMetadata) => {
      // A frame after the requested time is the previous one, drawn once more.
      if (frame.mediaTime > seconds + 0.0005) callback = video.requestVideoFrameCallback(presented)
      else finish(frame.mediaTime)
    }
    let callback = video.requestVideoFrameCallback(presented)
    timer = setTimeout(() => finish(null), 4000)
    video.addEventListener('seeked', seeked, { once: true })
    video.currentTime = seconds
  })
}
