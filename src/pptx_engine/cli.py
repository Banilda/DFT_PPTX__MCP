from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from .editor import edit_template
from .service import analyze_directory
from .templates import load_registry, parse_roles, select_template, set_template_roles


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="pptx-engine", description="Analyze and safely edit PowerPoint templates.")
    sub = parser.add_subparsers(dest="command", required=True)

    analyze = sub.add_parser("analyze", help="Analyze every PPTX below an input directory.")
    analyze.add_argument("--input", type=Path, default=Path("input"))
    analyze.add_argument("--output", type=Path, default=Path("output/analysis"))
    analyze.add_argument("--no-render", action="store_true", help="Skip PowerPoint PNG export.")

    select = sub.add_parser("select-template", help="Copy one source slide into the three-template registry.")
    select.add_argument("source", type=Path)
    select.add_argument("slide", type=int)
    select.add_argument("template_id")
    select.add_argument("--role", action="append", default=[], metavar="SHAPE=ROLE")
    select.add_argument("--templates-dir", type=Path, default=Path("output/templates"))
    select.add_argument("--registry", type=Path, default=Path("output/templates/registry.json"))

    listing = sub.add_parser("list-templates", help="Print the template registry.")
    listing.add_argument("--registry", type=Path, default=Path("output/templates/registry.json"))

    roles = sub.add_parser("set-roles", help="Replace role assignments for an existing template.")
    roles.add_argument("template_id")
    roles.add_argument("--role", action="append", required=True, metavar="SHAPE=ROLE")
    roles.add_argument("--registry", type=Path, default=Path("output/templates/registry.json"))

    edit = sub.add_parser("edit", help="Replace text in a marked shape in a copied template.")
    edit.add_argument("template_id")
    edit.add_argument("shape_name")
    edit.add_argument("text")
    edit.add_argument("output", type=Path)
    edit.add_argument("--registry", type=Path, default=Path("output/templates/registry.json"))
    edit.add_argument("--preview", type=Path)
    return parser


def main(argv: list[str] | None = None) -> int:
    args = _parser().parse_args(argv)
    try:
        if args.command == "analyze":
            results = analyze_directory(args.input, args.output, render=not args.no_render)
            print(f"Analyzed {len(results)} presentation(s).")
        elif args.command == "select-template":
            entry = select_template(
                args.source, args.slide, args.template_id, args.templates_dir,
                args.registry, parse_roles(args.role),
            )
            print(entry.model_dump_json(indent=2))
        elif args.command == "list-templates":
            print(load_registry(args.registry).model_dump_json(indent=2))
        elif args.command == "set-roles":
            entry = set_template_roles(args.template_id, parse_roles(args.role), args.registry)
            print(entry.model_dump_json(indent=2))
        elif args.command == "edit":
            registry = load_registry(args.registry)
            entry = next((item for item in registry.templates if item.id == args.template_id), None)
            if entry is None:
                raise ValueError(f"Unknown template id: {args.template_id}")
            preview = args.preview or args.output.with_suffix(".png")
            result = edit_template(Path(entry.template_file), args.shape_name, args.text, args.output, preview)
            print(result.model_dump_json(indent=2))
            if not result.unchanged_geometry_verified:
                return 2
        return 0
    except Exception as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
