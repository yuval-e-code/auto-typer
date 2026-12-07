#!/usr/bin/env python3
"""
Auto Typer — macOS launcher (run this instead of auto_typer.py).

Why this file exists
--------------------
On macOS 26 (Tahoe) and later, Apple's Text Input Sources API
(TISGetInputSourceProperty) must be called from the main thread; calling it
from any other thread kills the process with EXC_BREAKPOINT in
dispatch_assert_queue.  pynput reads the keyboard layout through that API
every time a keyboard Controller is created or a Listener thread starts.
Auto Typer creates its Controller inside the typing worker thread, so it
crashed the moment F8 was pressed.

The fix: read the layout ONCE, here, on the main thread, before any Tk window
exists, and hand pynput that cached value from then on.  The layout is just a
(keyboard_type, layout_bytes) tuple, so sharing it across threads is safe.
auto_typer.py itself is left untouched.
"""
import contextlib
import os
import platform
import runpy
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)

if platform.system() == "Darwin":
    import pynput._util.darwin as _pynput_darwin
    import pynput.keyboard._darwin as _pynput_keyboard_darwin

    with _pynput_darwin.keycode_context() as _ctx:   # main thread, before Tk
        _CACHED_KEYCODE_CONTEXT = _ctx

    @contextlib.contextmanager
    def _cached_keycode_context():
        yield _CACHED_KEYCODE_CONTEXT

    # Both modules hold their own reference to the function, so patch both.
    _pynput_darwin.keycode_context = _cached_keycode_context
    _pynput_keyboard_darwin.keycode_context = _cached_keycode_context

script = os.path.join(HERE, "auto_typer.py")
sys.argv = [script] + sys.argv[1:]
runpy.run_path(script, run_name="__main__")
