const TIMING = /^\s*(?:(\d+):)?(\d{1,2}):(\d{2})[,.](\d{1,3})\s*-->\s*(?:(\d+):)?(\d{1,2}):(\d{2})[,.](\d{1,3})/

function timestamp(hours: string | undefined, minutes: string, seconds: string, fraction: string) {
  return `${(hours || '0').padStart(2, '0')}:${minutes.padStart(2, '0')}:${seconds}.${fraction.padEnd(3, '0')}`
}

/** SubRip text as WebVTT text: keeps bold, italic and underline, drops fonts and positioning codes. */
function cueText(lines: string[]) {
  return lines
    .join('\n')
    .replace(/\{\\[^}]*\}/g, '')
    .replace(/<\/?font\b[^>]*>/gi, '')
    .replace(/&(?!(?:amp|lt|gt|nbsp|lrm|rlm);)/g, '&amp;')
    .replace(/<(?!\/?[biu]>)/gi, '&lt;')
    .replace(/-->/g, '--&gt;')
}

/**
 * The subtitles as WebVTT, the only format the video element reads.
 * @throws when the text holds no timed line at all
 */
export function toWebVtt(source: string) {
  const text = source.replace(/^\u{feff}/u, '').replace(/\r\n?/g, '\n')
  if (/^WEBVTT(?:[ \t\n]|$)/.test(text)) {
    if (!text.includes('-->')) throw new Error('This subtitle file has no timed lines.')
    return text
  }
  const cues: { timing: string; lines: string[] }[] = []
  for (const line of text.split('\n')) {
    const match = TIMING.exec(line)
    if (match) {
      // The line before a timing is that cue's number, not text of the cue before it.
      const previous = cues.at(-1)?.lines
      if (previous?.length && /^\s*\d+\s*$/.test(previous.at(-1) || '')) previous.pop()
      cues.push({ timing: `${timestamp(match[1], match[2], match[3], match[4])} --> ${timestamp(match[5], match[6], match[7], match[8])}`, lines: [] })
    } else if (cues.length && line.trim()) {
      // A blank line inside a cue would end it in WebVTT, so blank lines are left out.
      cues[cues.length - 1].lines.push(line.trim())
    }
  }
  if (!cues.length) throw new Error('This subtitle file has no timed lines.')
  return `WEBVTT\n\n${cues.filter((cue) => cue.lines.length).map((cue) => `${cue.timing}\n${cueText(cue.lines)}`).join('\n\n')}\n`
}
