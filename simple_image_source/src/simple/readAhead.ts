// src/simple/readAhead.ts
// Keeps the neighbours of the picture on screen read and decoded, so Next and Previous show them at once.
// Bounded: at most MAX_READY_PIXELS of decoded pictures (4 bytes each) are held, the likelier neighbour first,
// and everything is dropped when an edit starts, the window is hidden or nobody browses for a while.
// DOM-free: the host reads, decodes and checks files (main.tsx), so Node can test the bookkeeping.

/** 32 MP: about 128 MB, two 16 MP photos or one of 32 MP. */
export const MAX_READY_PIXELS = 32_000_000

export interface DecodedPicture {
  readonly width: number
  readonly height: number
  close(): void
}

export interface ReadAheadHost<Payload, Picture extends DecodedPicture> {
  read(path: string): Promise<Payload>
  /** Pixels the payload will decode to, or 0 when it should not be kept ready. */
  pixels(payload: Payload): number
  decode(payload: Payload): Promise<Picture>
  /** Whether the file is still the one that was read. */
  isCurrent(payload: Payload): Promise<boolean>
}

export interface ReadyPicture<Payload, Picture> {
  readonly payload: Payload
  readonly picture: Picture
}

export interface ReadAhead<Payload, Picture> {
  /** Gets `paths` ready one after another, most likely first, and drops every other picture. */
  prepare(paths: readonly string[]): void
  /** Hands over a ready picture (waiting for one that is on its way), or null. The caller closes it. */
  take(path: string): Promise<ReadyPicture<Payload, Picture> | null>
  clear(): void
  /** Decoded pixels held now. */
  readonly pixels: number
}

interface Entry<Payload, Picture> {
  readonly path: string
  readonly ready: Promise<ReadyPicture<Payload, Picture> | null>
  /** Someone took it, or it is no longer wanted: whoever finishes the decode must close it (dropped) or keep it. */
  dropped: boolean
  pixels: number
}

export function createReadAhead<Payload, Picture extends DecodedPicture>(
  host: ReadAheadHost<Payload, Picture>,
  maxPixels = MAX_READY_PIXELS,
): ReadAhead<Payload, Picture> {
  const entries = new Map<string, Entry<Payload, Picture>>()
  let generation = 0

  const held = () => [...entries.values()].reduce((sum, entry) => sum + entry.pixels, 0)

  const drop = (entry: Entry<Payload, Picture>) => {
    entries.delete(entry.path)
    entry.dropped = true
    void entry.ready.then((value) => value?.picture.close())
  }

  const start = (path: string): Entry<Payload, Picture> => {
    const load = async (): Promise<ReadyPicture<Payload, Picture> | null> => {
      const payload = await host.read(path)
      const pixels = host.pixels(payload)
      if (entry.dropped || !(pixels > 0) || held() + pixels > maxPixels) return null
      entry.pixels = pixels
      return { payload, picture: await host.decode(payload) }
    }
    const entry: Entry<Payload, Picture> = {
      path,
      dropped: false,
      pixels: 0,
      ready: Promise.resolve().then(load).catch(() => null).then((value) => {
        if (!value) entry.pixels = 0
        return value
      }),
    }
    entries.set(path, entry)
    return entry
  }

  return {
    get pixels() { return held() },
    prepare(paths) {
      generation += 1
      const current = generation
      for (const entry of [...entries.values()]) if (!paths.includes(entry.path)) drop(entry)
      void (async () => {
        for (const path of paths) {
          if (current !== generation) return
          await (entries.get(path) ?? start(path)).ready
        }
      })()
    },
    async take(path) {
      const entry = entries.get(path)
      if (!entry) return null
      entries.delete(path)
      const value = await entry.ready
      if (!value) return null
      if (await host.isCurrent(value.payload).catch(() => false)) return value
      value.picture.close()
      return null
    },
    clear() {
      generation += 1
      for (const entry of [...entries.values()]) drop(entry)
    },
  }
}
