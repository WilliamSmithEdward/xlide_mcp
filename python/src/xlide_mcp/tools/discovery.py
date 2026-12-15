"""Finding a file, and learning everything about it in one call.

`xlide_project_info` is deliberately one round trip. An agent that has to make six
calls to find out what a workbook holds spends most of a turn on orientation, and
the six answers are all cheap to produce together: the VBA project is opened once
and the package is read once.
"""

from __future__ import annotations

from pathlib import Path
from typing import Annotated, Any

from mcp.server.mcpserver import MCPServer
from pydantic import Field

from .. import project as project_layer
from .. import xlide_vscode
from ..config import Settings
from ..errors import ToolError
from ..hosts import CREATABLE, NOT_READABLE, host_info, iter_office_files, require_readable
from ..paths import require_writable, resolve_path
from ._common import bound, page, read_only, writes


def register(server: MCPServer, settings: Settings) -> None:
    @server.tool(
        name="xlide_list_projects",
        title="List Office files",
        annotations=read_only("List Office files"),
        description=(
            "Finds the Office files in this server's workspace and returns their absolute "
            "paths, host application and whether their VBA can be opened. Call this first "
            "when the user has not named a file. Covers Excel (.xlsm, .xlsb, .xlam, .xls, "
            "and .xlsx for Power Query and sheets), Word (.docm, .dotm, .doc), PowerPoint "
            "(.pptm, .potm), Access (.accdb, .mdb), and Visual Basic 6 projects (.vbp, "
            "whose modules are the files its manifest names). Files whose extension is "
            "recognized but not openable are listed with the reason, so a template or add-in "
            "is not silently missing. Use offset and next_offset to read large workspaces "
            "in pages."
        ),
    )
    def list_projects(
        subfolder: Annotated[
            str,
            Field(
                default="",
                description=(
                    "Limit the search to this folder. Empty searches every workspace root."
                ),
            ),
        ] = "",
        offset: Annotated[
            int, Field(default=0, ge=0, description="Skip this many files before a page.")
        ] = 0,
        max_results: Annotated[
            int, Field(default=2000, ge=1, le=2000, description="Return at most this many files.")
        ] = 2000,
    ) -> dict[str, Any]:
        roots = (
            [resolve_path(subfolder, settings, must_exist=True, must_be_file=False)]
            if subfolder.strip()
            else list(settings.effective_roots())
        )
        found: list[dict[str, Any]] = []
        for root in roots:
            if not root.is_dir():
                continue
            for path in iter_office_files(root, include_unreadable=True):
                info = host_info(path)
                entry: dict[str, Any] = {
                    "path": str(path),
                    "name": path.name,
                    "host": info.host,
                    "readable": info.readable,
                }
                if not info.readable:
                    entry["reason"] = info.reason
                found.append(entry)
        shown, next_offset = page(found, "files", offset, max_results)
        result: dict[str, Any] = {
            "roots": [str(r) for r in roots],
            "count": len(found),
            "files": shown,
            "offset": offset,
            "next_offset": next_offset,
        }
        if next_offset is not None:
            result["note"] = (
                f"{len(found)} files in all; call again with offset={next_offset} "
                "for the next page, or narrow the search with subfolder."
            )
        if not found:
            result["note"] = (
                "No Office files under "
                + ", ".join(str(r) for r in roots)
                + ". Ask the user for the path, or for the folder the server should watch."
            )
        return result

    @server.tool(
        name="xlide_project_info",
        title="Project summary",
        annotations=read_only("Project summary"),
        description=(
            "A summary of one Office file in a single call: its VBA modules with kinds "
            "and line counts, its UserForms, its Power Query queries, its worksheets with "
            "used ranges and named ranges, and whether the VBA project is password-protected "
            "or digitally signed. has_vba_project is false for a macro-enabled file saved "
            "before its first macro, which is normal: the first xlide_write_module gives it "
            "a project. Call this once per file before working on it. Each module carries a "
            "content_token for a guarded write. For .xlsb and .xls sheet details, call "
            "xlide_list_sheets on Windows with Excel. An unreadable form or query summary "
            "is reported as unknown rather than empty."
        ),
    )
    def project_info(
        file_path: Annotated[str, Field(description="Absolute path to the Office file.")],
    ) -> dict[str, Any]:
        path = resolve_path(file_path, settings)
        info = host_info(path)
        result: dict[str, Any] = {
            "path": str(path),
            "name": path.name,
            "host": info.host,
            "host_application": info.title,
            "vba_readable": info.readable,
        }
        if not info.readable:
            result["reason"] = info.reason
        else:
            with project_layer.open_project(path, info, settings=settings) as handle:
                modules = project_layer.read_modules(handle, info)
                status = project_layer.project_status(handle, info)
                result["has_vba_project"] = status.has_project
                if not status.has_project:
                    result["vba_note"] = project_layer.no_project_note(path, info)
                result["project_name"] = status.project_name
                shown, note = bound(
                    [m.summary() for m in modules],
                    "modules",
                    "Use xlide_search_modules to find the one you want.",
                )
                result["modules"] = shown
                result["module_count"] = len(modules)
                if note:
                    result["modules_note"] = note
                result["password_protected"] = status.password_protected
                result["digitally_signed"] = status.digitally_signed
                result.update(_form_names(handle))
            cautions = status.warnings()
            if cautions:
                result["cautions"] = cautions

        if info.supports_power_query:
            result["power_query"] = _query_summary(path)
        if info.supports_sheets:
            result.update(_sheet_summary(path))
        elif info.host == "excel":
            result["sheets_note"] = (
                f"Worksheet cells are not read from {info.extension}; its grid is not OOXML. "
                "Call xlide_list_sheets on Windows with Excel for sheet names and used ranges. "
                "The VBA project is fully readable."
            )
        return result

    @server.tool(
        name="xlide_validate_project",
        title="Validate VBA project",
        annotations=read_only("Validate VBA project"),
        description=(
            "Checks a file's VBA project for structural problems: records that disagree with "
            "each other, a module the directory names but the container does not hold, and "
            "the like. This is about the container, not about the code; use xlide_analyze for "
            "the code. Worth calling before risky work on an old or repaired file. Use offset "
            "and next_offset to read later problems from a damaged file."
        ),
    )
    def validate_project(
        file_path: Annotated[str, Field(description="Absolute path to the Office file.")],
        offset: Annotated[int, Field(default=0, ge=0, description="Problems to skip.")] = 0,
        max_results: Annotated[
            int, Field(default=300, ge=1, le=300, description="Most problems to return.")
        ] = 300,
    ) -> dict[str, Any]:
        path = resolve_path(file_path, settings)
        info = require_readable(path)
        with project_layer.open_project(path, info, settings=settings) as handle:
            has_project = project_layer.has_project(handle, info)
            validator = getattr(handle, "validate", None)
            if has_project and not callable(validator):
                return {
                    "path": str(path),
                    "supported": False,
                    "note": f"Structural validation is not implemented for {info.title} files.",
                }
            try:
                problems = list(validator()) if has_project else []
            except Exception as exc:
                raise ToolError(
                    f"Structural validation of {path.name} could not complete: {exc}. "
                    "The file may be damaged; inspect it in its Office application."
                ) from exc
        shown, next_offset = page(problems, "problems", offset, max_results)
        result: dict[str, Any] = {
            "path": str(path),
            "supported": True,
            "has_vba_project": has_project,
            "problem_count": len(problems),
            "problems": shown,
            "offset": offset,
            "next_offset": next_offset,
            "verdict": "clean" if not problems else "problems found",
        }
        if next_offset is not None:
            result["note"] = (
                f"{len(problems)} structural problems in all; call again with "
                f"offset={next_offset} for the next page."
            )
        if not has_project:
            result["note"] = project_layer.no_project_note(path, info)
        return result

    @server.tool(
        name="xlide_check_file",
        title="Check Office file integrity",
        annotations=read_only("Check Office file integrity"),
        description=(
            "Checks an Office file's on-disk package and container integrity without opening it "
            "in Office or executing VBA. Verifies ZIP payload decompression and CRCs, local "
            "headers and data descriptors, XML without DTDs, OPC content types and internal "
            "relationships, compound-file stream sizes and directory pointers, and supported VBA "
            "sources and forms. Access coverage is partial and reported as incomplete rather "
            "than certified healthy. Use this to diagnose damaged files or see whether stale ZIP "
            "local headers can be repaired with xlide_repair_file. Use offset and next_offset to "
            "read later issues."
        ),
    )
    def check_file(
        file_path: Annotated[str, Field(description="Absolute path to the Office file.")],
        offset: Annotated[int, Field(default=0, ge=0, description="Issues to skip.")] = 0,
        max_results: Annotated[
            int, Field(default=300, ge=1, le=300, description="Most issues to return.")
        ] = 300,
    ) -> dict[str, Any]:
        import pyopenvba

        path = resolve_path(file_path, settings)
        try:
            report = pyopenvba.check_file(path)
        except (pyopenvba.PyOpenVBAError, OSError, ValueError) as exc:
            raise ToolError(f"Integrity check of {path.name} could not complete: {exc}.") from exc

        issues = [_file_issue(issue) for issue in report.issues]
        shown, next_offset = page(issues, "issues", offset, max_results)
        repairable = sum(1 for issue in report.issues if issue.repairable)
        if report.ok:
            verdict = "clean"
        elif report.errors:
            verdict = "problems found"
        else:
            verdict = "incomplete"

        result: dict[str, Any] = {
            "path": str(path),
            "ok": bool(report.ok),
            "complete": bool(report.complete),
            "checked_parts": int(report.checked_parts),
            "error_count": len(report.errors),
            "warning_count": len(report.warnings),
            "repairable_count": repairable,
            "issue_count": len(issues),
            "issues": shown,
            "offset": offset,
            "next_offset": next_offset,
            "verdict": verdict,
        }
        notes: list[str] = []
        if next_offset is not None:
            notes.append(
                f"{len(issues)} issues in all; call again with offset={next_offset} "
                "for the next page."
            )
        if repairable:
            notes.append(
                f"{repairable} repairable ZIP local-header issue(s) found; "
                "xlide_repair_file can write a repaired copy to a new path."
            )
        if not report.complete:
            notes.append(
                "Coverage is incomplete for this container format; inspect the warnings "
                "rather than treating the file as certified healthy."
            )
        if notes:
            result["note"] = " ".join(notes)
        return result

    @server.tool(
        name="xlide_repair_file",
        title="Repair Office file ZIP headers",
        annotations=writes(
            "Repair Office file ZIP headers", destructive=False, idempotent=False
        ),
        description=(
            "Conservatively repairs stale ZIP local-header CRC and size fields in an Office file "
            "and writes the result to a new output path. Verifies every payload against the ZIP "
            "central directory and runs all supported container checks before writing; all "
            "compressed bytes, VBA code and digital signatures stay unchanged. Never overwrites "
            "the original file or an existing output path. Refuses any damage other than stale "
            "ZIP local headers, or any file whose check is incomplete. Does not recover corrupt "
            "content or rebuild Access databases."
        ),
    )
    def repair_file(
        file_path: Annotated[
            str, Field(description="Absolute path to the Office file to repair.")
        ],
        output_path: Annotated[
            str, Field(description="Absolute path to write the repaired copy. Must not exist.")
        ],
    ) -> dict[str, Any]:
        import pyopenvba

        require_writable(settings, "xlide_repair_file")
        path = resolve_path(file_path, settings)
        target = resolve_path(output_path, settings, must_exist=False)
        if target.exists():
            raise ToolError(
                f"{target} already exists. xlide_repair_file never overwrites an existing file; "
                "pick a new output_path."
            )
        if not target.parent.is_dir():
            raise ToolError(f"The output folder does not exist: {target.parent}.")

        try:
            repaired = pyopenvba.repair_file(path, output=target)
        except pyopenvba.FileRepairError as exc:
            report = getattr(exc, "report", None)
            detail = ""
            if report is not None and getattr(report, "issues", None):
                codes = ", ".join(dict.fromkeys(issue.code for issue in report.issues[:5]))
                detail = f" Issues reported: {codes}."
            raise ToolError(
                f"Cannot repair {path.name}: {exc}.{detail} "
                "Call xlide_check_file for the full integrity report."
            ) from exc
        except (pyopenvba.PyOpenVBAError, OSError, ValueError) as exc:
            raise ToolError(f"Repair of {path.name} failed: {exc}.") from exc

        changes = [_file_issue(change) for change in repaired.changes]
        result: dict[str, Any] = {
            "path": str(path),
            "output_path": str(repaired.output),
            "repaired": bool(changes),
            "change_count": len(changes),
            "changes": changes,
            "before": _check_summary(repaired.before),
            "after": _check_summary(repaired.after),
        }
        if not changes:
            result["note"] = "The file was already healthy and was copied unchanged."
        return result

    @server.tool(
        name="xlide_create_project",
        title="Create Office file or VBA project",
        annotations=writes(
            "Create Office file or VBA project", destructive=False, idempotent=False
        ),
        description=(
            "Creates a new Office file with an empty VBA project at the given absolute path, "
            "from a template the application itself authored, so it opens with no repair "
            "prompt. Extensions: .xlsm, .xlsb, .xlam, .docm, .pptm, .accdb, and .xlsx for a "
            "workbook with Power Query and no macros. It never overwrites a file or replaces "
            "a project that is already there. A .xlsm, .docm or .pptm saved before its first "
            "macro has no VBA project at all; xlide_write_module gives it one along with the "
            "first module. This tool also gives an existing .docm or .accdb with no project "
            "the empty one its application makes."
        ),
    )
    def create_project(
        file_path: Annotated[
            str,
            Field(
                description=(
                    "Absolute path to create, whose extension picks the format, or an existing "
                    ".docm or .accdb with no VBA project."
                )
            ),
        ],
    ) -> dict[str, Any]:
        require_writable(settings, "xlide_create_project")
        path = resolve_path(file_path, settings, must_exist=False)
        if path.exists():
            return _add_project(path, settings=settings)
        extension = path.suffix.lower()
        if extension not in CREATABLE:
            hint = NOT_READABLE.get(extension, "")
            raise ToolError(
                f"Cannot create {extension or 'a file with no extension'}. "
                f"Creatable: {', '.join(sorted(CREATABLE))}." + (f" {hint}" if hint else "")
            )
        if not path.parent.is_dir():
            raise ToolError(f"The folder does not exist: {path.parent}.")

        if extension == ".xlsx":
            import pyopenvba

            with pyopenvba.PowerQueryWorkbook.create_new(path) as book:
                book.save()
            return {
                "path": str(path),
                "created": True,
                "host": "excel",
                "note": "A .xlsx has no VBA project. It holds Power Query and sheets.",
            }

        info = host_info(path)
        from ..hosts import container_class

        handle = container_class(info).create_new(path)
        try:
            handle.save()
        finally:
            handle.close()
        return {
            "path": str(path),
            "created": True,
            "host": info.host,
            "note": (
                "Empty VBA project. Add code with xlide_write_module, which creates a module "
                "that does not exist yet."
            ),
        }

    @server.tool(
        name="xlide_doctor",
        title="What this machine can do",
        annotations=read_only("What this machine can do"),
        description=(
            "Reports what this server can reach: its workspace roots, whether it is read-only, "
            "which optional layers are installed, and, on Windows, which Office applications "
            "are available to run macros and tests. Call it when a tool reports something "
            "missing, or before promising the user a test run."
        ),
    )
    def doctor() -> dict[str, Any]:
        import platform
        import sys

        report: dict[str, Any] = {
            "server_version": _version(),
            "python": sys.version.split()[0],
            "platform": platform.platform(),
            "workspace_roots": [str(r) for r in settings.effective_roots()],
            "read_only": settings.read_only,
            "paths_outside_roots_allowed": settings.allow_outside_roots,
            "layers": {
                "files": _probe("pyopenvba"),
                "analysis": _probe("pyvbaanalysis"),
                "execution": _probe("pyvbaharness"),
            },
        }
        from .execution import office_report
        from .live import live_report

        report["execution"] = office_report()
        report["live_sessions"] = live_report()
        return report


def _add_project(path: Path, *, settings: Settings) -> dict[str, Any]:
    """Give an existing file with no VBA project the one its application makes.

    Refused for everything else, with the reason: a file that has a project keeps
    it, and a format that cannot take one is named rather than written to.

    Word keeps a project with no code in it, ThisDocument alone. Access also
    keeps an empty project once one has been created. Excel and PowerPoint write
    none until it holds a module, so the first xlide_write_module brings theirs.
    """
    if not path.is_file():
        raise ToolError(f"{path} exists and is not a file.")
    info = host_info(path)
    if not info.readable or not project_layer.can_add_project(info):
        raise ToolError(
            f"{path} already exists. This tool never overwrites a file; pick another path, "
            "or work on the existing one."
        )
    with project_layer.open_project(path, info, settings=settings) as handle:
        if project_layer.has_project(handle, info):
            raise ToolError(
                f"{path} already exists, with a VBA project. This tool never overwrites a "
                "file or replaces a project; write modules into it with xlide_write_module."
            )
        if info.host not in {"word", "access"}:
            raise ToolError(
                f"{path} already exists, with no VBA project, and an empty one cannot be "
                f"added to it: {info.title} writes no project until it holds code, and "
                "neither does this server. Write the first module with xlide_write_module, "
                f"which gives the file the project {info.title} would make, with the module "
                "in it."
            )
        project_layer.ensure_project(handle, info, path)
        modules = [m.name for m in project_layer.read_modules(handle, info)]
        project_layer.save(handle, info, path=path)
    with project_layer.open_project(path, info, settings=settings) as handle:
        kept = project_layer.has_project(handle, info)
    result: dict[str, Any] = {
        "path": str(path),
        "created": False,
        "vba_project_created": kept,
        "host": info.host,
        "modules": modules if kept else [],
        "note": (
            f"{path.name} now has the empty VBA project Access makes before its first "
            "module. Add code with xlide_write_module."
            if info.host == "access"
            else f"{path.name} now has the VBA project Word makes for a first macro, "
            "ThisDocument and nothing else. Add code with xlide_write_module."
        ),
    }
    notice = xlide_vscode.file_changed(path, "vba", tool="xlide_create_project")
    if notice:
        result["xlide_vscode"] = notice
    return result


def _file_issue(issue: Any) -> dict[str, Any]:
    return {
        "code": str(issue.code),
        "severity": str(issue.severity),
        "location": str(issue.location),
        "message": str(issue.message),
        "repairable": bool(issue.repairable),
    }


def _check_summary(report: Any) -> dict[str, Any]:
    return {
        "ok": bool(report.ok),
        "complete": bool(report.complete),
        "checked_parts": int(report.checked_parts),
        "error_count": len(report.errors),
        "warning_count": len(report.warnings),
    }


def _version() -> str:
    from ..server import __version__

    return __version__


def _probe(module: str) -> dict[str, Any]:
    try:
        imported = __import__(module)
    except ImportError as exc:
        return {"available": False, "reason": str(exc)}
    return {"available": True, "version": getattr(imported, "__version__", "unknown")}


def _form_names(handle: Any) -> dict[str, Any]:
    try:
        return {"forms": [form.name for form in handle.forms()]}
    except Exception as exc:
        return {
            "forms": None,
            "forms_error": f"The forms could not be read: {exc}",
        }


def _query_summary(path: Path) -> dict[str, Any]:
    import pyopenvba

    try:
        with pyopenvba.PowerQueryWorkbook(path) as book:
            names = list(book.query_names())
    except pyopenvba.PowerQueryError as exc:
        return {"count": None, "queries": None, "error": f"The queries could not be read: {exc}"}
    except Exception as exc:
        return {"count": None, "queries": None, "error": f"The queries could not be read: {exc}"}
    return {"count": len(names), "queries": names}


def _sheet_summary(path: Path) -> dict[str, Any]:
    from .. import cells

    try:
        sheets = [s.summary() for s in cells.sheets(path)]
        named = [{"name": n.name, "refers_to": n.refers_to} for n in cells.named_ranges(path)]
        charts = cells.chart_sheets(path)
    except cells.CellsError as exc:
        return {"sheets_note": str(exc)}
    out: dict[str, Any] = {"sheets": sheets}
    if charts:
        out["chart_sheets"] = charts
    if named:
        out["named_ranges"] = named
    return out
