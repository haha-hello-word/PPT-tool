"""Command-line entry points for generation, editing, and project history."""

import argparse
from dataclasses import asdict
import json
from pathlib import Path
import sqlite3

from ppt_agent import workflow
from ppt_agent.pptx_io import build_deck, inspect_deck
from ppt_agent.qa import make_preview
from ppt_agent.schemas import DeckSpec, Patch
from ppt_agent.sources import load_sources
from ppt_agent.versions import VersionStore


def main() -> None:
    parser = argparse.ArgumentParser(prog="python -m ppt_agent")
    subcommands = parser.add_subparsers(dest="command", required=True)

    generate = subcommands.add_parser("generate")
    generate.add_argument("spec", type=Path)
    generate.add_argument("output", type=Path)
    generate.add_argument("--source", type=Path, action="append", default=[])

    inspect = subcommands.add_parser("inspect")
    inspect.add_argument("input", type=Path)

    preview = subcommands.add_parser("preview")
    preview.add_argument("input", type=Path)
    preview.add_argument("output", type=Path)
    preview.add_argument("--slide", type=int, required=True)
    preview.add_argument("--font", type=Path, required=True)
    preview.add_argument("--font-index", type=int, default=0)

    project = subcommands.add_parser("project")
    commands = project.add_subparsers(dest="action", required=True)
    initialize = commands.add_parser("init")
    initialize.add_argument("project", type=Path)
    initialize.add_argument("input", type=Path)
    initialize.add_argument("--generated", action="store_true", help="输入是本工具生成的文稿")

    apply = commands.add_parser("apply")
    apply.add_argument("project", type=Path)
    apply.add_argument("patch", type=Path)
    apply.add_argument("--source", type=Path, action="append", default=[])
    apply.add_argument("--font", type=Path)
    apply.add_argument("--font-index", type=int, default=0)

    for action in ("confirm", "discard"):
        command = commands.add_parser(action)
        command.add_argument("project", type=Path)
        command.add_argument("run_id")

    commands.add_parser("status").add_argument("project", type=Path)
    commands.add_parser("undo").add_argument("project", type=Path)
    checkout = commands.add_parser("checkout")
    checkout.add_argument("project", type=Path)
    checkout.add_argument("version_id")

    args = parser.parse_args()
    try:
        if args.command == "generate":
            spec = DeckSpec.model_validate_json(args.spec.read_bytes())
            output = build_deck(spec, load_sources(args.source), args.output)
            print(output)
        elif args.command == "inspect":
            print(inspect_deck(args.input).model_dump_json(indent=2))
        elif args.command == "preview":
            deck = inspect_deck(args.input)
            if not 1 <= args.slide <= len(deck.slides):
                parser.error(f"页码必须在 1 到 {len(deck.slides)} 之间")
            image, overflow = make_preview(
                deck, deck.slides[args.slide - 1].slide_id, args.font,
                font_index=args.font_index,
            )
            image.save(args.output)
            print(f"{args.output} | 文字溢出对象 ID：{overflow}")
        else:
            print(json.dumps(_project_command(args), ensure_ascii=False, indent=2, default=str))
    except (OSError, ValueError, sqlite3.Error) as exc:
        parser.exit(1, f"{exc}\n")


def _project_command(args) -> dict:
    if args.action == "init":
        store = workflow.initialize(args.project, args.input, generated=args.generated)
        return asdict(store.active()[0])

    store = VersionStore(args.project)
    if args.action == "apply":
        patch = Patch.model_validate_json(args.patch.read_bytes())
        run_id, report = workflow.start_edit(
            store, patch, load_sources(args.source), font_path=args.font, font_index=args.font_index,
        )
        return {
            "run_id": run_id,
            "candidate": str(store.root / "candidates" / f"{run_id}.pptx"),
            "report": report.model_dump(mode="json"),
        }
    if args.action == "confirm":
        return asdict(store.confirm(args.run_id))
    if args.action == "discard":
        store.discard(args.run_id)
        return {"discarded": args.run_id}
    if args.action == "undo":
        return asdict(store.checkout())
    if args.action == "checkout":
        return asdict(store.checkout(args.version_id))
    return store.status()


if __name__ == "__main__":
    main()
