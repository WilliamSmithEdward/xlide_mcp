"""Write the repo's normative tool contract out of the running Python server.

The contract is derived, never hand-maintained. A hand-written one drifts from the
implementation the first time someone adds an argument and forgets the document,
and a port verified against a drifted contract is verified against nothing.

    python tools/export_contract.py          # write ../contract/tool-surface.json
    python tools/export_contract.py --check   # fail if the file is out of date

`--check` is what CI runs. It is the mechanism that keeps the promise: change a
tool without regenerating, and the build stops.

The upstream versions recorded here are the point of the whole file. The Python
implementation tracks pyOpenVBA, pyOfficeEditor, pyvbaanalysis and pyvbaharness; a
port tracks the Python implementation. Stamping which upstream versions a contract
reflects is what turns "we are behind" into a diff someone can act on.
"""

from __future__ import annotations

import argparse
import asyncio
import contextlib
import hashlib
import json
import sys
from importlib import metadata
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parents[2]
CONTRACT_PATH = REPO_ROOT / "contract" / "tool-surface.json"

# Distribution name to import name. They differ for pyOpenVBA, and the import
# name is what actually answers.
UPSTREAM = {
    "pyOpenVBA": "pyopenvba",
    "pyOfficeEditor": "pyofficeeditor",
    "pyvbaanalysis": "pyvbaanalysis",
    "pyvbaharness": "pyvbaharness",
}


def build_contract() -> dict[str, Any]:
    from xlide_mcp import Settings, __version__, build_server
    from xlide_mcp.instructions import SERVER_INSTRUCTIONS

    server = build_server(Settings())
    tools = asyncio.run(server.list_tools())

    exported: list[dict[str, Any]] = []
    for tool in sorted(tools, key=lambda t: t.name):
        annotations = tool.annotations
        exported.append(
            {
                "name": tool.name,
                "title": tool.title or "",
                "description": tool.description or "",
                "input_schema": _strip_schema_titles(tool.input_schema or {}),
                "annotations": {
                    "read_only": bool(annotations and annotations.read_only_hint),
                    "destructive": bool(annotations and annotations.destructive_hint),
                    "idempotent": bool(annotations and annotations.idempotent_hint),
                },
            }
        )

    body: dict[str, Any] = {
        "contract_version": __version__,
        "reference_implementation": "python",
        "server": {"name": server.name, "instructions": SERVER_INSTRUCTIONS},
        "tool_count": len(exported),
        "tools": exported,
        # Which upstream libraries this build was generated against. Recorded so a
        # port can tell whether it is behind, and deliberately outside the digest
        # and outside --check: it describes the machine that ran the export, not
        # the surface. A developer's editable checkout is routinely ahead of the
        # released versions CI installs, and a drift check that failed on that
        # would be a check nobody could keep green.
        "generated_with": {
            "upstream": {
                dist: _version(dist, module) for dist, module in sorted(UPSTREAM.items())
            }
        },
    }
    body["digest"] = _digest(body)
    return body


def _strip_schema_titles(node: Any) -> Any:
    """Drop cosmetic JSON Schema ``title`` annotations from ``input_schema``.

    Pydantic and ``mcp`` versions add or remove auto-generated ``title`` keys
    on parameter and model schemas without changing the wire contract. Strip
    them from schema objects while preserving any actual property or ``$defs``
    entry literally named ``title`` (such as ``add_chart``'s ``title`` arg).
    """
    if isinstance(node, list):
        return [_strip_schema_titles(item) for item in node]
    if not isinstance(node, dict):
        return node
    cleaned: dict[str, Any] = {}
    for key, value in node.items():
        if key == "title":
            continue
        if key in ("properties", "$defs") and isinstance(value, dict):
            cleaned[key] = {k: _strip_schema_titles(v) for k, v in value.items()}
        else:
            cleaned[key] = _strip_schema_titles(value)
    return cleaned


def _version(distribution: str, module_name: str) -> str:
    """The version actually in use, from whichever source is further ahead.

    Neither source is reliable on its own, and both failures have been seen here.
    An editable install keeps the metadata from whenever it was installed, so a
    sibling checkout that moved on reads 1.2.0 from metadata and 2.1.1 from the
    module. A released package can ship the opposite: pyOfficeEditor 0.2.1 has
    `__version__ = "0.1.0"` left behind in its `__init__`, so the module
    under-reports by two releases.

    Taking the later of the two is right for both. A version only ever moves
    forwards, so whichever source claims more is the one that was updated, and
    the one that claims less is the half of a two-part write that got missed.
    """
    found: list[str] = []
    try:
        imported = __import__(module_name)
    except ImportError:
        pass
    else:
        declared = getattr(imported, "__version__", "")
        if declared:
            found.append(str(declared))
    with contextlib.suppress(metadata.PackageNotFoundError):
        found.append(metadata.version(distribution))

    if not found:
        return "not installed"
    return max(found, key=_ordering)


def _ordering(version: str) -> tuple[int, ...]:
    """A version as numbers, for comparing two of them.

    Anything non-numeric sorts as zero rather than raising. This decides which
    of two strings to print, so a version scheme nobody anticipated should give
    a slightly odd answer, not stop the export.
    """
    parts: list[int] = []
    for piece in version.split("."):
        digits = "".join(c for c in piece if c.isdigit())
        parts.append(int(digits) if digits else 0)
    return tuple(parts)


#  Keys that describe the export rather than the surface. A port pins the digest
#  to mean "this tool surface", so a value that moves without the surface moving
#  must not be in it.
_NOT_NORMATIVE = frozenset({"digest", "generated_with", "contract_version"})


def _digest(body: dict[str, Any]) -> str:
    """A hash of the surface itself: the server and its tools, nothing else."""
    payload = {key: value for key, value in body.items() if key not in _NOT_NORMATIVE}
    encoded = json.dumps(payload, sort_keys=True, separators=(",", ":")).encode("utf-8")
    return "sha256:" + hashlib.sha256(encoded).hexdigest()


def _comparable(contract: dict[str, Any]) -> dict[str, Any]:
    """The part of the contract a drift check is about: the surface, not the export."""
    return {key: value for key, value in contract.items() if key != "generated_with"}


def render(contract: dict[str, Any]) -> str:
    return json.dumps(contract, indent=2, sort_keys=True) + "\n"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--check",
        action="store_true",
        help="Do not write. Exit 1 if the checked-in contract is out of date.",
    )
    parser.add_argument("--out", type=Path, default=CONTRACT_PATH)
    args = parser.parse_args(argv)

    contract = build_contract()
    rendered = render(contract)

    if args.check:
        if not args.out.is_file():
            print(
                f"{args.out} does not exist. Run: python tools/export_contract.py",
                file=sys.stderr,
            )
            return 1
        try:
            current = json.loads(args.out.read_text(encoding="utf-8"))
        except ValueError as exc:
            print(f"{args.out} is not readable JSON: {exc}", file=sys.stderr)
            return 1
        if _comparable(current) != _comparable(contract):
            print(
                f"{args.out} is out of date: the tool surface changed.\n"
                "Regenerate it with: python tools/export_contract.py\n"
                "Then port the change to every other implementation in this repo.",
                file=sys.stderr,
            )
            return 1
        if args.out.read_text(encoding="utf-8") != rendered:
            # Same surface, different machine. Worth saying, never worth failing.
            print(
                f"{args.out.name} was generated against different upstream versions than "
                "this machine has. The surface itself is current.",
                file=sys.stderr,
            )
        print(f"{args.out.name} is current ({contract['tool_count']} tools).")
        return 0

    args.out.parent.mkdir(parents=True, exist_ok=True)
    # Written LF on every platform. The repository normalizes to LF, so an
    # artifact regenerated on Windows with native line endings would read as
    # modified the moment it was written.
    args.out.write_text(rendered, encoding="utf-8", newline="\n")
    print(f"Wrote {args.out} ({contract['tool_count']} tools, {contract['digest']}).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
