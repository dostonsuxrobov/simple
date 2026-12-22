// src/simple/album.ts
// The folder list behind Next and Previous.

/**
 * Where `current` is in `paths`, or -1. The exact name wins: Linux folders can hold A.jpg and a.jpg side by
 * side. Only without one does upper/lower case not matter (Windows may report a path in another case).
 */
export function albumIndexOf(paths: readonly string[], current: string): number {
  const exact = paths.indexOf(current)
  if (exact >= 0) return exact
  const folded = current.toLowerCase()
  return paths.findIndex((entry) => entry.toLowerCase() === folded)
}

/** The album right after `path` opened: the pictures already listed when it is one of them (the folder is read again afterwards). */
export function albumFor(current: { readonly paths: string[] }, path: string | null): { paths: string[]; index: number } {
  if (!path) return { paths: [], index: -1 }
  const index = albumIndexOf(current.paths, path)
  return index >= 0 ? { paths: current.paths, index } : { paths: [path], index: 0 }
}
