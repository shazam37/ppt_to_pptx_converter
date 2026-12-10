"""Entry point.

GUI mode (default when double-clicked / no arguments):
    ppt2pptx

CLI mode (arguments present):
    python -m ppt2pptx deck.ppt talk2.ppt -o ~/converted
    python -m ppt2pptx --folder ~/decks -o ~/converted --workers 4
"""

import argparse
import os
import sys

from . import converter, engine


def _run_cli(args) -> int:
    inputs = list(args.inputs)
    if args.folder:
        inputs.append(args.folder)
    files = converter.collect_inputs(inputs, recursive=args.recursive)
    if not files:
        print("No .ppt files found.", file=sys.stderr)
        return 2

    outdir = os.path.abspath(args.outdir)
    print(f"{len(files)} file(s) -> {outdir}")

    def progress_cb(info):
        name = os.path.basename(info["file"])
        if info["status"] == "done":
            print(f"  [{info['index']}/{info['total']}] {name} -> OK")
        elif info["status"] == "failed":
            print(f"  [{info['index']}/{info['total']}] {name} -> FAILED: {info['detail']}", file=sys.stderr)
        elif info["status"] == "skipped":
            print(f"  [{info['index']}/{info['total']}] {name} -> skipped ({info['detail']})")

    eng = engine.get_engine()
    if not eng:
        print("First run: downloading the LibreOffice engine (one-time)…")

        last_pct = {"v": -1}

        def cli_progress(stage, d, t, detail):
            if stage == "download" and t:
                pct = int(d / t * 100)
                if pct >= last_pct["v"] + 5:
                    last_pct["v"] = pct
                    print(f"\r  {detail} {pct:3d}%", end="", flush=True)
            else:
                print(f"\r  {detail}        ", end="", flush=True)

        try:
            eng = engine.ensure_engine(progress_cb=cli_progress)
            print()
        except engine.EngineError as e:
            print(f"\nEngine setup failed: {e}", file=sys.stderr)
            if isinstance(e, engine.SofficeNotFound):
                print(
                    "If you know where it was installed, set PPT2PPTX_SOFFICE to the\n"
                    "full path of soffice.exe and run the command again.",
                    file=sys.stderr,
                )
            return 2
    print(f"Engine ({eng.source}): {eng.version()}")

    try:
        results = converter.convert_batch(
            files,
            outdir,
            eng,
            progress_cb=progress_cb,
            workers=args.workers,
            overwrite=not args.no_overwrite,
        )
    except converter.Cancelled:
        print("Cancelled.", file=sys.stderr)
        return 130

    failed = [r for r in results if r["status"] == "failed"]
    if failed and eng.source == "system":
        print(
            f"{len(failed)} file(s) failed with the system LibreOffice; "
            "it may be broken. Downloading the built-in portable engine and retrying…",
            file=sys.stderr,
        )
        eng = engine.ensure_engine(skip_system=True)
        print(f"Engine ({eng.source}): {eng.version()}")
        try:
            results = converter.convert_batch(
                [r["file"] for r in failed],
                outdir,
                eng,
                progress_cb=progress_cb,
                workers=args.workers,
                overwrite=True,
            )
        except converter.Cancelled:
            print("Cancelled.", file=sys.stderr)
            return 130
        failed = [r for r in results if r["status"] == "failed"]
    elif failed and eng.source == "app" and not engine.validate_engine(eng.soffice_path):
        print(
            f"{len(failed)} file(s) failed and the built-in engine appears damaged "
            "(often antivirus interference). Re-downloading a fresh engine and retrying…",
            file=sys.stderr,
        )
        engine.reset_engine()
        eng = engine.ensure_engine(skip_system=True)
        print(f"Engine ({eng.source}): {eng.version()}")
        try:
            results = converter.convert_batch(
                [r["file"] for r in failed],
                outdir,
                eng,
                progress_cb=progress_cb,
                workers=args.workers,
                overwrite=True,
            )
        except converter.Cancelled:
            print("Cancelled.", file=sys.stderr)
            return 130
        failed = [r for r in results if r["status"] == "failed"]
    done = sum(1 for r in results if r["status"] == "done")
    print(f"Done: {done} converted, {len(failed)} failed.")
    return 1 if failed else 0


def main(argv=None) -> int:
    has_args = len(sys.argv[1:]) > 0
    if not has_args:
        from . import gui

        gui.run()
        return 0

    p = argparse.ArgumentParser(
        prog="ppt2pptx",
        description="Batch-convert legacy .ppt files to .pptx (zero-install, portable).",
    )
    p.add_argument("inputs", nargs="*", help=".ppt files (or a folder containing them)")
    p.add_argument("-o", "--outdir", default=".", help="output folder for .pptx files (default: current dir)")
    p.add_argument("--folder", help="additional folder to scan for .ppt files")
    p.add_argument("-r", "--recursive", action="store_true", help="scan folders recursively")
    p.add_argument("--workers", type=int, default=converter.guess_default_workers(), help="parallel conversions")
    p.add_argument("--no-overwrite", action="store_true", help="skip files whose .pptx output already exists")
    p.add_argument("--gui", action="store_true", help="force GUI mode even with arguments")
    args = p.parse_args(argv)

    if args.gui:
        from . import gui

        gui.run()
        return 0

    try:
        return _run_cli(args)
    except FileNotFoundError as e:
        print(f"Not found: {e.filename}", file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        print("Cancelled.", file=sys.stderr)
        return 130


if __name__ == "__main__":
    raise SystemExit(main())
