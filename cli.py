#!/usr/bin/env python3
"""
cli.py
------
Command-line / headless-service entry point (no GUI required).
Useful for running on a server, in Task Scheduler / cron, or as a
Windows Service / systemd unit.

The PDF folder only needs to be set up ONCE, with --configure. After
that, the service (or any later run) can be started with no arguments
at all — it reads the saved folder from config.json — so restarting
the laptop / the Windows service never requires re-entering the folder.

Usage
-----
One-time setup (writes config.json, does not run extraction):
    python cli.py --configure --folder "C:\\path\\to\\pdfs" --output "C:\\path\\to\\reports"

Run once, using the saved config:
    python cli.py

Run once, overriding the saved folder just for this run:
    python cli.py --folder ./pdfs --output ./reports

Run as a persistent watch-folder service (auto-processes new PDFs),
using the saved config — this is what the Windows service uses:
    python cli.py --watch

Include sub-folders too:
    python cli.py --recursive
"""

from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path

from core.config import AppConfig, load_config, save_config
from core.pipeline import process_folder, setup_logging
from core.watcher import FolderWatcher


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract data from PDFs into a professional Excel report.")
    parser.add_argument(
        "--configure", action="store_true",
        help="Save --folder/--output/etc. to config.json once, then exit (no extraction runs).",
    )
    parser.add_argument("--folder", "-f", default=None, help="Folder containing the PDF files. Only needed once (or to override the saved folder).")
    parser.add_argument("--output", "-o", default=None, help="Folder to save the Excel report (defaults to --folder).")
    parser.add_argument("--recursive", "-r", action="store_true", help="Also scan sub-folders.")
    parser.add_argument(
        "--name-filter", default=None,
        help='Only process PDFs whose filename contains this text (case-insensitive). Default: "proforma". Use "" to disable.',
    )
    parser.add_argument(
        "--merge-from", default=None, metavar="FICHIER.xlsx",
        help="Reporte dans le invoice_summary.xlsx du dossier configure les modifications "
             "(colonnes G a J) faites dans une COPIE du fichier, puis quitte.",
    )
    parser.add_argument("--watch", "-w", action="store_true", help="Run continuously, watching the folder for new PDFs.")
    args = parser.parse_args()

    logger = setup_logging()
    saved = load_config()

    # ---------------------------------------------------------------- --configure
    if args.configure:
        if not args.folder:
            print("ERROR: --configure requires --folder (the PDF folder to remember).", file=sys.stderr)
            return 1
        cfg = AppConfig(
            pdf_folder=str(Path(args.folder).expanduser().resolve()),
            output_folder=str(Path(args.output).expanduser().resolve()) if args.output else "",
            name_filter=args.name_filter if args.name_filter is not None else "proforma",
            recursive=bool(args.recursive),
            protect_sheet=saved.protect_sheet if saved else True,
        )
        path = save_config(cfg)
        print(f"Saved configuration to {path}")
        print(f"  PDF folder:    {cfg.pdf_folder}")
        print(f"  Output folder: {cfg.output_folder or '(same as PDF folder)'}")
        print(f"  Name filter:   '{cfg.name_filter}'")
        print("You can now run the service with no arguments, e.g.:  cli.py --watch")
        return 0

    # ---------------------------------------------------------------- --merge-from
    if args.merge_from:
        import shutil
        from datetime import datetime
        from core.excel_writer import merge_manual_columns
        from core.pipeline import LOG_DIR

        copy_path = Path(args.merge_from.strip().strip('"')).expanduser().resolve()
        base = args.output or (saved.output_folder if saved and saved.output_folder else None) \
            or args.folder or (saved.pdf_folder if saved else None)
        if not base:
            print("ERREUR : dossier non configure. Lancez d'abord --configure.", file=sys.stderr)
            return 1
        target = Path(base).expanduser().resolve() / "invoice_summary.xlsx"
        if not copy_path.is_file():
            print(f"ERREUR : fichier introuvable : {copy_path}", file=sys.stderr)
            return 1
        if not target.is_file():
            print(f"ERREUR : fichier cible introuvable : {target}", file=sys.stderr)
            return 1
        if copy_path == target:
            print("ERREUR : la copie et le fichier OneDrive sont le meme fichier.", file=sys.stderr)
            return 1
        if (target.parent / ("~$" + target.name)).exists():
            print("ERREUR : fermez d'abord invoice_summary.xlsx dans Excel, puis relancez.", file=sys.stderr)
            return 1
        backup_dir = LOG_DIR / "sauvegardes"
        backup_dir.mkdir(parents=True, exist_ok=True)
        backup = backup_dir / f"invoice_summary_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        shutil.copy2(target, backup)
        stats = merge_manual_columns(copy_path, target)
        logger.info("Merge from %s into %s: %s", copy_path, target, stats)
        print(f"Fusion terminee dans : {target}")
        print(f"  Lignes de la copie       : {stats['rows_in_copy']}")
        print(f"  Lignes retrouvees        : {stats['rows_matched']}")
        print(f"  Cellules mises a jour    : {stats['cells_updated']}")
        print(f"  Lignes de la copie absentes du fichier OneDrive : {stats['rows_not_found']}")
        print(f"  Sauvegarde de securite   : {backup}")
        return 0

    # ------------------------------------------------ Resolve folder/output/etc.
    # Priority: explicit CLI flag > saved config.json > error.
    folder_str = args.folder or (saved.pdf_folder if saved else None)
    if not folder_str:
        print(
            "ERROR: no PDF folder given, and none saved yet.\n"
            'Run this once first:  cli.py --configure --folder "C:\\path\\to\\pdfs"',
            file=sys.stderr,
        )
        return 1

    output_str = args.output or (saved.output_folder if saved else None) or None
    name_filter = args.name_filter if args.name_filter is not None else (saved.name_filter if saved else "proforma")
    recursive = args.recursive or (bool(saved.recursive) if saved else False)

    folder = Path(folder_str).expanduser().resolve()
    output = Path(output_str).expanduser().resolve() if output_str else None

    if args.watch:
        # At boot, OneDrive / the user profile may not be mounted yet: wait
        # (up to 30 min) instead of exiting, so the service really comes up
        # on its own after every restart.
        waited = 0
        while not (folder.exists() and folder.is_dir()):
            if waited == 0:
                logger.warning("Folder not available yet (OneDrive still starting?): %s - waiting...", folder)
            if waited >= 1800:
                logger.error("Folder still not available after 30 min: %s", folder)
                return 1
            time.sleep(10)
            waited += 10
        logger.info("Starting watch-folder service on: %s", folder)
    elif not folder.exists() or not folder.is_dir():
        logger.error("Folder does not exist: %s", folder)
        print(f"ERROR: folder does not exist: {folder}", file=sys.stderr)
        return 1

    if args.watch:

        def _on_change():
            process_folder(folder, output, recursive=recursive, name_filter=name_filter)

        # Run once immediately on startup (catches every PDF that reached
        # OneDrive while the PC was off). A failure here (file still syncing,
        # Excel open...) must never kill the service: retry every 30 s, and
        # the periodic re-scan keeps trying afterwards anyway.
        for attempt in range(1, 11):
            try:
                _on_change()
                break
            except Exception:
                logger.exception("Startup scan failed (attempt %d/10), retrying in 30 s", attempt)
                time.sleep(30)
        watcher = FolderWatcher(folder, _on_change)
        watcher.run_forever()
        return 0

    report_path = process_folder(folder, output, recursive=recursive, name_filter=name_filter)
    print(f"Report generated: {report_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
