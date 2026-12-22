/**
 * WordCanvas draws its ribbon, bars, menus and dialogs with its own style sheets in
 * Office greys and blue, and adds some of them only when they are first needed. This
 * rewrites the colours, shadows and fonts of those sheets to Simple's shared shadcn
 * tokens (src/simple-io/shadcn.css) as each one is added, so every engine surface
 * matches the rest of the window without overriding it selector by selector.
 *
 * Kept as they are: reds (errors, deletions), and the swatches that show the user's own
 * text and highlight colours.
 */

/** Rules whose colours stand for document content, not for chrome. */
const CONTENT_RULE = /\.cw-fmtbar-(?:hl|color)\b/;
const LARGE_SHADOW = "var(--shadow-md)";

interface Tone {
  saturation: number;
  lightness: number;
  hue: number;
}

function toneOf(hex: string): Tone {
  const digits = hex.length < 6 ? [...hex.slice(0, 3)].map((digit) => digit + digit).join("") : hex.slice(0, 6);
  const [red, green, blue] = [0, 2, 4].map((at) => parseInt(digits.slice(at, at + 2), 16) / 255);
  const max = Math.max(red, green, blue);
  const min = Math.min(red, green, blue);
  const range = max - min;
  const lightness = (max + min) / 2;
  if (!range) return { saturation: 0, lightness, hue: 0 };
  const hue = max === red ? ((green - blue) / range + 6) % 6 : max === green ? (blue - red) / range + 2 : (red - green) / range + 4;
  return { saturation: range / (1 - Math.abs(2 * lightness - 1)), lightness, hue: hue * 60 };
}

/** The token for one hard-coded colour, by what it paints. */
function tokenFor(hex: string, property: string): string {
  const { saturation, lightness, hue } = toneOf(hex);
  // Greys of the engine carry a slight tint; very light ones measure as saturated.
  const chromatic = saturation > 0.25 && (lightness < 0.93 || saturation > 0.6);
  if (chromatic && (hue < 20 || hue > 340)) {
    if (property.startsWith("background")) return lightness > 0.7 ? "color-mix(in oklab, var(--destructive) 10%, var(--background))" : "var(--destructive)";
    return property.startsWith("border") && lightness > 0.7 ? "color-mix(in oklab, var(--destructive) 35%, var(--background))" : "var(--destructive)";
  }
  if (property.startsWith("background")) {
    if (chromatic) return lightness > 0.7 ? "var(--accent)" : "var(--primary)";
    if (lightness > 0.99) return "var(--background)";
    return lightness > 0.95 ? "var(--muted)" : lightness > 0.7 ? "var(--accent)" : "var(--primary)";
  }
  if (property.startsWith("border") || property.startsWith("outline")) {
    if (chromatic) return lightness > 0.7 ? "var(--border-strong)" : "var(--ring)";
    return lightness > 0.86 ? "var(--border)" : lightness > 0.6 ? "var(--input)" : "var(--foreground)";
  }
  if (lightness > 0.95) return "var(--primary-foreground)";
  return chromatic || lightness < 0.3 ? "var(--foreground)" : "var(--muted-foreground)";
}

function declaration(source: string): string {
  const at = source.indexOf(":");
  if (at < 0) return source;
  const property = source.slice(0, at).trim().toLowerCase();
  let value = source.slice(at + 1);
  if (property.startsWith("--") || property === "content" || value.includes("--cw-author")) return source;
  if (property === "text-transform" && /uppercase/.test(value)) return `${property}:none`;
  if (property === "letter-spacing") return `${property}:normal`;
  if (property === "box-shadow") {
    if (/inset/.test(value)) return `${property}:${value.replace(/#[0-9a-f]{3,8}\b/gi, "var(--foreground)")}`;
    // A spread without blur is a ring, anything softer is elevation.
    if (/^\s*0 0 0 \d/.test(value)) return `${property}:0 0 0 2px var(--border-strong)`;
    const blur = Number(/^\s*0 -?\d+(?:px)? (\d+)px/.exec(value)?.[1] ?? 0);
    return blur ? `${property}:${blur > 6 ? LARGE_SHADOW : "var(--shadow-xs)"}` : source;
  }
  if (property === "font" || property === "font-family") {
    value = value.replace(/(?:(?:"[^"]+"|'[^']+'|[A-Z][a-zA-Z]+)\s*,\s*)*(?:(?<![\w-])sans-serif|(?<=\s)Arial\s*$)/, "var(--font-sans)");
  }
  if (property === "font" || property === "font-size") value = value.replace(/(?<![\d.])(?:9|10)(?:\.\d+)?px/, "11px");
  if (/#[0-9a-f]{3}/i.test(value)) value = value.replace(/#([0-9a-f]{8}|[0-9a-f]{6}|[0-9a-f]{3,4})\b/gi, (_all, hex: string) => tokenFor(hex, property));
  return `${property}:${value}`;
}

/** The engine style sheet in Simple's tokens. */
export function neutralEngineCss(css: string): string {
  return css.replace(/\/\*[\s\S]*?\*\//g, "").replace(/([^{}]+)\{([^{}]*)\}/g, (rule, selector: string, body: string) => {
    // Key frames have no colours; Simple has no use for the engine's own dark variant.
    if (/^\s*(?:from|to|[\d.%,\s]+)$/.test(selector) || CONTENT_RULE.test(selector)) return rule;
    return `${selector}{${body.split(/;(?![^(]*\))/).map((part) => (part.trim() ? declaration(part) : "")).filter(Boolean).join(";")}}`;
  });
}

/** Keeps every engine style sheet neutral, including those added later. Call before the editor mounts. */
export function installEngineTheme(head: HTMLHeadElement = document.head): void {
  const restyle = (node: Node) => {
    if (!(node instanceof HTMLStyleElement) || node.dataset.simpleTheme) return;
    const css = node.textContent ?? "";
    if (!/\.(?:cw-|rib-|wordcanvas-)/.test(css)) return;
    node.dataset.simpleTheme = "neutral";
    node.textContent = neutralEngineCss(css);
  };
  head.querySelectorAll("style").forEach(restyle);
  // Runs before the next paint, so the original colours never show.
  new MutationObserver((records) => {
    for (const record of records) record.addedNodes.forEach(restyle);
  }).observe(head, { childList: true });
}
