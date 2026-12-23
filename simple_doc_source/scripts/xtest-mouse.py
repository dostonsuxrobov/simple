"""Real mouse input on an X display, for the drag tests. Reads "move X Y", "down" and "up" lines from stdin."""
import ctypes
import sys

x11 = ctypes.CDLL('libX11.so.6')
xtst = ctypes.CDLL('libXtst.so.6')
x11.XOpenDisplay.restype = ctypes.c_void_p
x11.XFlush.argtypes = [ctypes.c_void_p]
xtst.XTestFakeMotionEvent.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_ulong]
xtst.XTestFakeButtonEvent.argtypes = [ctypes.c_void_p, ctypes.c_uint, ctypes.c_int, ctypes.c_ulong]
display = x11.XOpenDisplay(None)
if not display:
    sys.exit('no display')
for line in sys.stdin:
    word, *rest = line.split()
    if word == 'move':
        xtst.XTestFakeMotionEvent(display, -1, int(rest[0]), int(rest[1]), 0)
    elif word in ('down', 'up'):
        xtst.XTestFakeButtonEvent(display, 1, 1 if word == 'down' else 0, 0)
    x11.XFlush(display)
    print('ok', flush=True)
