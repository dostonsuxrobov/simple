/** A press becomes a drag after this many pixels. */
const DRAG_DISTANCE = 5;
/** A file dropped back on this window arrives a moment after the drag is over. */
const SETTLE_MS = 500;

export interface DragOut {
  /** Whether there is a document to give now. */
  enabled(): boolean;
  /** Makes the file and resolves its path. */
  prepare(): Promise<string>;
  start(path: string): Promise<void>;
  onStarted(): void;
  onNotice(message: string): void;
  onProblem(error: unknown): void;
}

interface Session {
  readonly pointerId: number;
  readonly startX: number;
  readonly startY: number;
  phase: "press" | "drag" | "leaving";
  file: Promise<string> | null;
}

/**
 * Dragging the document out of the window by its name. The file is made once the pointer
 * moves; the system's own drag can only start with the button down, so it starts when the
 * pointer is out and the file is there.
 */
export function installDragOut(label: HTMLElement, options: DragOut): void {
  let session: Session | null = null;
  /** The system is dragging our document: this window does not take it back. */
  let outside = false;

  const end = () => {
    if (!session) return;
    const root = document.documentElement;
    if (root.hasPointerCapture(session.pointerId)) root.releasePointerCapture(session.pointerId);
    session = null;
    delete document.body.dataset.draggingOut;
  };

  const takeOut = async (current: Session) => {
    if (current.phase !== "drag") return;
    current.phase = "leaving";
    try {
      const path = await current.file!;
      if (session !== current || current.phase !== "leaving") return;
      end();
      outside = true;
      try {
        await options.start(path);
      } finally {
        window.setTimeout(() => { outside = false; }, SETTLE_MS);
      }
      options.onStarted();
    } catch (error) {
      if (session === current) end();
      options.onProblem(error);
    }
  };

  label.addEventListener("pointerdown", (event) => {
    if (event.button !== 0 || !event.isPrimary || event.pointerType === "touch" || session || !options.enabled()) return;
    session = { pointerId: event.pointerId, startX: event.clientX, startY: event.clientY, phase: "press", file: null };
  });
  // The caret stays in the document.
  label.addEventListener("mousedown", (event) => event.preventDefault());

  window.addEventListener("pointermove", (event) => {
    const current = session;
    if (!current || event.pointerId !== current.pointerId) return;
    const { clientX: x, clientY: y } = event;
    if (current.phase === "press") {
      if (Math.hypot(x - current.startX, y - current.startY) < DRAG_DISTANCE) return;
      current.phase = "drag";
      try { document.documentElement.setPointerCapture(current.pointerId); } catch { /* the button is already up */ }
      document.body.dataset.draggingOut = "true";
      current.file = options.prepare();
      // A problem is told when the pointer leaves the window.
      current.file.catch(() => {});
    }
    event.stopPropagation();
    if (x <= 0 || y <= 0 || x >= window.innerWidth - 1 || y >= window.innerHeight - 1) void takeOut(current);
    // Back before the file was ready.
    else if (current.phase === "leaving") current.phase = "drag";
  }, true);
  window.addEventListener("pointerup", (event) => {
    if (!session || event.pointerId !== session.pointerId) return;
    const early = session.phase === "leaving";
    end();
    if (early) options.onNotice("The PDF was still being made. Drag the name out once more.");
  }, true);
  window.addEventListener("pointercancel", (event) => { if (session?.pointerId === event.pointerId) end(); }, true);
  window.addEventListener("keydown", (event) => {
    if (event.key !== "Escape" || !session) return;
    event.preventDefault();
    event.stopPropagation();
    end();
  }, true);
  // Switching to another program with the button down.
  window.addEventListener("blur", () => { if (session) void takeOut(session); });
  for (const type of ["dragenter", "dragover", "drop"] as const) {
    window.addEventListener(type, (event) => {
      if (!outside) return;
      event.preventDefault();
      event.stopPropagation();
      if (event.dataTransfer) event.dataTransfer.dropEffect = "none";
    }, true);
  }
}
