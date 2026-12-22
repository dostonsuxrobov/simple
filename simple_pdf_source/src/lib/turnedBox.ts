interface Box { left: number; top: number; width: number; height: number }

/**
 * The CSS box for content that is turned clockwise about its middle and then
 * covers `box`: a form field on a turned page reads the way the page does.
 */
export function turnedBox(box: Box, degrees: number): Box & { transform?: string } {
  const turn = ((degrees % 360) + 360) % 360
  if (!turn) return box
  const transform = `rotate(${turn}deg)`
  if (turn === 180) return { ...box, transform }
  return {
    left: box.left + (box.width - box.height) / 2,
    top: box.top + (box.height - box.width) / 2,
    width: box.height,
    height: box.width,
    transform,
  }
}
