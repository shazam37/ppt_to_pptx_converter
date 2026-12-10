"""PyInstaller entry point (relative imports need a real package context)."""

from ppt2pptx.__main__ import main

if __name__ == "__main__":
    raise SystemExit(main())
