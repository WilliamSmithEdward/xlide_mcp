"""Write the repo's conformance corpus: the behaviour every implementation owes.

The tool contract says what the arguments are. This says what the answers mean,
which is the part a port gets wrong. Each case is a short script of tool calls and
a set of assertions over the last one's result, in a vocabulary small enough that
a runner in any language is an afternoon's work.

The cases are defined here in Python rather than typed as JSON so the VBA source
in them keeps its CRLF line endings through one escaping layer instead of two.
The artifact is the JSON; the Python suite runs the JSON, not this file, so a case
that is wrong fails in Python before any port ever sees it.

    python tools/export_conformance.py           # write ../contract/conformance.json
    python tools/export_conformance.py --check   # fail if it is out of date

Placeholders inside arguments:
    ${fixture}          the path of the case's fixture file
    ${folder:name}      a scratch folder, created on first use
    ${step[N].path}     a value from an earlier step's result, 0-based

Assertions, all optional, over the last step's result:
    equals, not_equals, contains, not_contains, starts_with,
    at_least (a count, or a collection's length),
    type ("string" | "number" | "boolean" | "array" | "object" | "null")
A step may instead declare `error_contains`, which requires it to fail with that
text in the message.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parents[2]
CONFORMANCE_PATH = REPO_ROOT / "contract" / "conformance.json"

CRLF = "\r\n"

HELPERS = CRLF.join(
    [
        "Option Explicit",
        "",
        "Public Function AddNums(ByVal a As Long, ByVal b As Long) As Long",
        "    AddNums = a + b",
        "End Function",
        "",
        "Public Sub Greet()",
        "    Dim who As String",
        '    who = "world"',
        '    Debug.Print "hello " & who',
        "End Sub",
        "",
    ]
)

ACCESS_MODULE = CRLF.join(
    [
        "Option Compare Database",
        "Option Explicit",
        "",
        "Public Function Twice(ByVal n As Long) As Long",
        "    Twice = n * 2",
        "End Function",
        "",
    ]
)

VB6_HELPERS = CRLF.join(
    [
        'Attribute VB_Name = "Helpers"',
        "Option Explicit",
        "",
        "Public Function AddNums(ByVal a As Long, ByVal b As Long) As Long",
        "    AddNums = a + b",
        "End Function",
        "",
    ]
)

# A VB6 form keeps a designer block ahead of its attributes. It is what VB draws
# the form from, it is not code, and handing it to an agent as editable source
# invites an edit that stops the project loading.
VB6_FORM = CRLF.join(
    [
        "VERSION 5.00",
        "Begin VB.Form Form1 ",
        '   Caption         =   "Demo"',
        "End",
        'Attribute VB_Name = "Form1"',
        "Option Explicit",
        "",
        "Private Sub Form_Load()",
        "    Debug.Print AddNums(1, 2)",
        "End Sub",
        "",
    ]
)

BROKEN = CRLF.join(
    [
        "Option Explicit",
        "",
        "Public Sub Broken()",
        "    Dim n As Long",
        '    n = "not a number"',
        "End Sub",
        "",
    ]
)
TWO_ERRORS = BROKEN.replace(
    '    n = "not a number"', '    n = "first"' + CRLF + '    n = "second"'
)

FIXTURES: dict[str, Any] = {
    "workbook": {
        "kind": "excel-macro-workbook",
        "file_name": "Budget.xlsm",
        "why": (
            "A macro-enabled workbook created from the application's own template, with one "
            "standard module added. The module analyzes clean on purpose: a fixture that "
            "analyzes dirty makes every analysis case argue with the fixture."
        ),
        "modules": [{"name": "Helpers", "kind": "standard", "source": HELPERS}],
    },
    "word_document": {
        "kind": "word-document",
        "file_name": "Report.docm",
        "why": (
            "A host that is not Excel, so the refusals that turn on which application a "
            "file belongs to have a real subject rather than a hypothetical one."
        ),
        "modules": [],
    },
    "committed_workbook": {
        "kind": "excel-macro-workbook-in-a-git-repository",
        "file_name": "Budget.xlsm",
        "why": (
            "The same workbook, committed to a git repository at the workspace root with "
            "the file marked binary. A normalizing filter would corrupt the container, so "
            "a runner that skips that step tests a broken fixture rather than the tool."
        ),
        "modules": [{"name": "Helpers", "kind": "standard", "source": HELPERS}],
        "git": {"commit_message": "the workbook as it was", "attributes": "*.xlsm binary"},
    },
    "access_database": {
        "kind": "access-database",
        "file_name": "App.accdb",
        "why": (
            "The host that is different. Access keeps its VBA in the database rather than a "
            "vbaProject.bin, its container class releases differently, its save takes no "
            "signature flag, and it spells a module's kind as a string where the package "
            "hosts give an enum. Every one of those differences was a real defect first."
        ),
        "modules": [{"name": "Helpers", "kind": "standard", "source": ACCESS_MODULE}],
        "tables": [
            {"name": "Orders", "columns": [{"name": "Id", "type": "long"}]},
        ],
        "queries": [{"name": "AllOrders", "sql": "SELECT * FROM Orders;"}],
    },
    "vb6_project": {
        "kind": "visual-basic-6-project",
        "file_name": "Demo.vbp",
        "why": (
            "A .vbp is a text manifest whose modules are files on disk. It is in the surface "
            "because reading it AS a project - which files are modules, what each is called "
            "inside VB, and analyzing them together - is what a file tool cannot do alone."
        ),
        "files": {
            "Demo.vbp": CRLF.join(
                [
                    "Type=Exe",
                    "Form=Form1.frm",
                    "Module=Helpers; Helpers.bas",
                    'Startup="Form1"',
                    'Name="DemoProject"',
                    "MajorVer=1",
                    "",
                ]
            ),
            "Helpers.bas": VB6_HELPERS,
            "Form1.frm": VB6_FORM,
        },
        "encoding": "The machine's ANSI code page, which is what VB6 writes.",
    },
    "vb6_project_reaching_outside": {
        "kind": "visual-basic-6-project",
        "file_name": "Shared.vbp",
        "why": (
            "A manifest is input the server does not control, and the module files it names "
            "are paths like any other: this one names a module two folders above the "
            "workspace. Whether that file exists does not matter, because the boundary is "
            "checked first."
        ),
        "files": {
            "Shared.vbp": CRLF.join(
                [
                    "Type=Exe",
                    "Module=Helpers; ..\\..\\Helpers.bas",
                    'Name="Shared"',
                    "",
                ]
            ),
        },
        "encoding": "The machine's ANSI code page, which is what VB6 writes.",
    },
    "access_designs": {
        "kind": "access-database",
        "file_name": "Designs.accdb",
        "why": (
            "A database holding both kinds of design, because they live in separate "
            "collections and a reader that knows about only one reports the other as absent."
        ),
        "forms": [
            {
                "name": "Summary",
                "caption": "Totals",
                "width": 8000,
                "height": 3000,
                "controls": [
                    {
                        "type": "Label",
                        "name": "Title",
                        "left": 240,
                        "top": 240,
                        "width": 2000,
                        "height": 300,
                        "caption": "Hello",
                    }
                ],
            }
        ],
        "reports": [
            {
                "name": "Monthly",
                "controls": [
                    {
                        "type": "Label",
                        "name": "Banner",
                        "section": "PageHeaderSection",
                        "caption": "Header",
                    }
                ],
            }
        ],
    },
    "crowded_workbook": {
        "kind": "excel-macro-workbook",
        "file_name": "Crowded.xlsm",
        "why": (
            "More modules than any listing returns, so the bound and the note that explains "
            "it have something to act on. A legacy project of this size is ordinary."
        ),
        "modules": [
            {
                "name": "Mod000 .. Mod319",
                "kind": "standard",
                "source": "Any short standard module; 320 of them, numbered to three digits.",
            }
        ],
    },
    "loaded_query": {
        "kind": "excel-workbook",
        "file_name": "Loaded.xlsx",
        "why": (
            "A workbook whose one query is loaded onto a sheet, so the case about removing "
            "every part of it has all the parts to remove."
        ),
        "power_query": [
            {
                "name": "Numbers",
                "formula": "let Source = {1..10} in Source",
                "load_to_sheet": {"columns": ["Value"], "cell": "A1"},
            }
        ],
    },
    "workbook_with_a_form": {
        "kind": "excel-macro-workbook",
        "file_name": "Forms.xlsm",
        "why": (
            "A workbook holding a UserForm, which is two things that have to agree: a "
            "designer storage and a code module of the same name. Every case about keeping "
            "them together needs one."
        ),
        "forms": [
            {
                "name": "Wizard",
                "caption": "Setup",
                "width": 300,
                "height": 200,
                "controls": [
                    {"type": "CommandButton", "name": "Ok", "left": 12, "top": 12}
                ],
            }
        ],
    },
    "shapes_workbook": {
        "kind": "shipped-binary",
        "file_name": "Shapes.xlsm",
        "repository_path": "python/tests/fixtures/shapes.xlsm",
        "why": (
            "The one fixture shipped as a binary rather than described. A Forms-toolbar "
            "button lives in a VML shape, a ctrlProp part, a <controls> entry and a hidden "
            "DrawingML twin, and only Excel writes all four in agreement, so no library can "
            "build this. Copy it from the repository. Excel 16 authored it, and "
            "python/tests/test_shapes_live.py rebuilds it and checks it still reads the same."
        ),
        "contents": (
            "One sheet, Controls: RunButton, a Forms button at B2:C3 running "
            "Module1.DoTheThing with the caption 'Run it'; GoShape, a rectangle at E2:G4 "
            "running the same procedure with the text 'Go'; Ready, a check box at B6:D7 "
            "captioned 'Ready?' and linked to $D$6."
        ),
    },
    "plain_workbook": {
        "kind": "excel-workbook",
        "file_name": "Data.xlsx",
        "why": (
            "A workbook with no VBA project at all, carrying one Power Query. It pins the "
            "rule that Power Query and worksheet cells are reachable where macros are not."
        ),
        "power_query": [{"name": "Numbers", "formula": "let Source = {1..10} in Source"}],
    },
    "no_vba_workbook": {
        "kind": "shipped-binary",
        "file_name": "Empty.xlsm",
        "repository_path": "python/tests/fixtures/no_vba/workbook.xlsm",
        "why": (
            "A workbook Excel saved as .xlsm before any macro existed, which has no "
            "vbaProject.bin at all. Shipped because the point is what Excel writes: a "
            "library building a workbook would put a project in it. pyOpenVBA's "
            "scripts/measure_no_vba.py made it."
        ),
        "contents": "One empty sheet, Sheet1, and no VBA project.",
    },
    "no_vba_database": {
        "kind": "shipped-binary",
        "file_name": "Empty.accdb",
        "repository_path": "python/tests/fixtures/no_vba/database.accdb",
        "why": (
            "A database Access saved before its first module, form, report or macro. "
            "It has no VBA project, and pyOpenVBA 6.3 can give it one."
        ),
        "contents": "An Access database with no VBA project or user objects.",
    },
    "signed_workbook": {
        "kind": "excel-macro-workbook",
        "file_name": "Budget.xlsm",
        "why": (
            "The workbook fixture with a digital signature where Office keeps one for a "
            "zip-based file: a part beside vbaProject.bin, not its streams. The bytes are "
            "not a real signature; what is under test is where the file says one is, which "
            "is what Excel reads VBASigned from."
        ),
        "modules": [{"name": "Helpers", "kind": "standard", "source": HELPERS}],
        "signature": {
            "part": "xl/vbaProjectSignature.bin",
            "content": "Any bytes.",
            "relationship": (
                "From xl/_rels/vbaProject.bin.rels, of type "
                "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature."
            ),
            "content_type": (
                "An Override for /xl/vbaProjectSignature.bin in [Content_Types].xml, "
                "application/vnd.ms-office.vbaProjectSignature."
            ),
        },
    },
}

# A sheet to filter, calculate and chart. The cases write it with
# xlide_write_cells, so a port builds nothing new for them.
SALES = [
    ["Region", "Amount"],
    ["West", 120],
    ["East", 80],
    ["West", 45],
    ["North", 300],
    ["East", 10],
]

WORD_CODE = CRLF.join(
    [
        "Option Explicit",
        "",
        "Public Sub Report()",
        "    Dim doc As Word.Document",
        "    Set doc = Nothing",
        "End Sub",
        "",
    ]
)


def case(
    case_id: str,
    why: str,
    fixture: str | None,
    steps: list[dict[str, Any]],
    expect: list[dict[str, Any]] | None = None,
    requires: str = "files",
) -> dict[str, Any]:
    entry: dict[str, Any] = {
        "id": case_id,
        "why": why,
        "requires": requires,
        "steps": steps,
    }
    if fixture:
        entry["fixture"] = fixture
    if expect:
        entry["expect"] = expect
    return entry


def step(tool: str, arguments: dict[str, Any], error_contains: str = "") -> dict[str, Any]:
    entry: dict[str, Any] = {"tool": tool, "arguments": arguments}
    if error_contains:
        entry["error_contains"] = error_contains
    return entry


def cases() -> list[dict[str, Any]]:
    out: list[dict[str, Any]] = []

    # ---------------------------------------------------------------- reading
    out.append(
        case(
            "project-info.reports-the-write-guards",
            "Before writing, an agent has to know whether the project is protected or signed. "
            "Both facts are present and false on an ordinary file, never merely absent.",
            "workbook",
            [step("xlide_project_info", {"file_path": "${fixture}"})],
            [
                {"path": "host", "equals": "excel"},
                {"path": "vba_readable", "equals": True},
                {"path": "password_protected", "equals": False},
                {"path": "digitally_signed", "equals": False},
                {"path": "modules", "at_least": 1},
            ],
        )
    )
    out.append(case(
        "list-sheets.reports-the-file-backed-grid",
        "A caller needs a real sheet name and source before choosing a cell range.",
        "workbook",
        [step("xlide_list_sheets", {"file_path": "${fixture}"})],
        [
            {"path": "source", "equals": "file"},
            {"path": "sheets[0].name", "equals": "Sheet1"},
            {"path": "named_ranges", "type": "array"},
        ],
    ))
    out.append(case(
        "validate-project.distinguishes-a-clean-container",
        "Structural validation and source analysis answer different questions; a clean "
        "container reports a supported check with no structural problems.",
        "workbook",
        [step("xlide_validate_project", {"file_path": "${fixture}"})],
        [
            {"path": "supported", "equals": True},
            {"path": "problem_count", "equals": 0},
            {"path": "verdict", "equals": "clean"},
        ],
    ))
    out.append(case(
        "check-file.reports-clean-container",
        "Container integrity checking verifies ZIP payloads, XML, relationships and VBA "
        "without opening Office; a healthy workbook reports ok, complete and clean.",
        "workbook",
        [step("xlide_check_file", {"file_path": "${fixture}"})],
        [
            {"path": "ok", "equals": True},
            {"path": "complete", "equals": True},
            {"path": "error_count", "equals": 0},
            {"path": "verdict", "equals": "clean"},
        ],
    ))
    out.append(case(
        "repair-file.copies-healthy-file-to-new-path",
        "Repairing a healthy file writes an unchanged copy to a new output path and "
        "reports zero changes.",
        "workbook",
        [
            step(
                "xlide_repair_file",
                {"file_path": "${fixture}", "output_path": "${folder:repaired-copy}"},
            )
        ],
        [
            {"path": "repaired", "equals": False},
            {"path": "change_count", "equals": 0},
            {"path": "after.ok", "equals": True},
        ],
    ))
    out.append(case(
        "repair-file.refuses-existing-output",
        "Repair never overwrites the original file or any existing output file.",
        "workbook",
        [
            step(
                "xlide_repair_file",
                {"file_path": "${fixture}", "output_path": "${fixture}"},
                error_contains="already exists",
            )
        ],
    ))
    out.append(case(
        "page-setup.reports-print-settings",
        "The sheet's print settings are readable without opening Excel.",
        "workbook",
        [step("xlide_page_setup", {"file_path": "${fixture}", "sheet": "Sheet1"})],
        [
            {"path": "sheet", "equals": "Sheet1"},
            {"path": "margins", "type": "object"},
            {"path": "print_area", "type": "array"},
        ],
    ))
    out.append(case(
        "rules.exposes-the-diagnostic-catalogue",
        "A caller can discover the rule catalogue before explaining an analysis finding.",
        None,
        [step("xlide_rules", {})],
        [
            {"path": "count", "at_least": 100},
            {"path": "rules", "at_least": 100},
        ],
    ))
    out.append(
        case(
            "read-module.strips-the-attribute-header",
            "A read returns what the VBA editor shows. The Attribute VB_* header is managed "
            "for the caller, and an agent that edits it by hand breaks a module's binding.",
            "workbook",
            [
                step(
                    "xlide_read_module",
                    {"file_path": "${fixture}", "module_name": "Helpers"},
                )
            ],
            [
                {"path": "module", "equals": "Helpers"},
                {"path": "kind", "equals": "standard"},
                {"path": "source", "not_contains": "Attribute VB_Name"},
                {"path": "source", "contains": "Public Function AddNums"},
                {"path": "content_token", "starts_with": "xlide1:"},
            ],
        )
    )
    out.append(
        case(
            "read-module.include-header-shows-it",
            "The header is reachable when it is genuinely wanted, so the default hiding it "
            "costs nothing.",
            "workbook",
            [
                step(
                    "xlide_read_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Helpers",
                        "include_header": True,
                    },
                )
            ],
            [{"path": "source", "contains": "Attribute VB_Name"}],
        )
    )
    out.append(
        case(
            "module-names.match-without-case",
            "VBA compares names without case, so every tool that takes a module name does too.",
            "workbook",
            [
                step(
                    "xlide_read_module",
                    {"file_path": "${fixture}", "module_name": "hELPers"},
                )
            ],
            [{"path": "module", "equals": "Helpers"}],
        )
    )
    out.append(
        case(
            "read-module.missing-names-what-exists",
            "A refusal that lists the modules that do exist saves the round trip an agent "
            "would otherwise spend discovering them.",
            "workbook",
            [
                step(
                    "xlide_read_module",
                    {"file_path": "${fixture}", "module_name": "Nope"},
                    error_contains="Helpers",
                )
            ],
        )
    )
    out.append(
        case(
            "list-procedures.joins-a-continued-signature",
            "A declaration split over lines with trailing underscores is one procedure. "
            "Reporting it as several is worse than reporting none.",
            "workbook",
            [
                step(
                    "xlide_write_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Wrapped",
                        "source": CRLF.join(
                            [
                                "Option Explicit",
                                "",
                                "Public Function Pair(ByVal a As Long, _",
                                "                     ByVal b As Long) As Long",
                                "    Pair = a + b",
                                "End Function",
                                "",
                            ]
                        ),
                    },
                ),
                step(
                    "xlide_list_procedures",
                    {"file_path": "${fixture}", "module_name": "Wrapped"},
                ),
            ],
            [
                {"path": "procedures", "at_least": 1},
                {"path": "procedures[0].name", "equals": "Pair"},
                {"path": "procedures[0].kind", "equals": "Function"},
            ],
        )
    )
    out.append(
        case(
            "list-procedures.token-guards-an-edit",
            "A procedure listing returns its module token, so its line can be edited "
            "without a separate module read.",
            "workbook",
            [
                step(
                    "xlide_list_procedures",
                    {"file_path": "${fixture}", "module_name": "Helpers"},
                ),
                step(
                    "xlide_edit_module",
                    {"file_path": "${fixture}", "module_name": "Helpers",
                     "expected_content_token": "${step[0].content_token}",
                     "edits": [
                         {"start_line": "${step[0].procedures[0].line}",
                          "end_line": "${step[0].procedures[0].line}",
                          "replacement": (
                              "Private Function AddNums(ByVal a As Long, "
                              "ByVal b As Long) As Long"
                          )},
                     ]},
                ),
            ],
            [{"path": "applied", "equals": True},
             {"path": "diff", "contains": "+Private Function AddNums"}],
        )
    )
    out.append(
        case(
            "read-module.empty-body-is-readable",
            "An empty module still returns its token and an empty body, so it can be edited.",
            "workbook",
            [
                step(
                    "xlide_write_module",
                    {"file_path": "${fixture}", "module_name": "Blank", "source": ""},
                ),
                step(
                    "xlide_read_module",
                    {"file_path": "${fixture}", "module_name": "Blank"},
                ),
            ],
            [{"path": "source", "equals": ""},
             {"path": "total_lines", "equals": 0},
             {"path": "first_line", "equals": 0},
             {"path": "content_token", "type": "string"}],
        )
    )
    out.append(
        case(
            "read-module.refuses-reversed-slice",
            "A reversed line range is refused with a reason rather than returning empty text.",
            "workbook",
            [
                step(
                    "xlide_read_module",
                    {"file_path": "${fixture}", "module_name": "Helpers",
                     "start_line": 5, "end_line": 3},
                    error_contains="end_line 3 is before start_line 5",
                ),
            ],
        )
    )

    out.append(
        case(
            "search-modules.token-guards-a-line-edit",
            "Search returns both a matching line and its module token, so a caller can "
            "make a guarded edit without reading the module again.",
            "workbook",
            [
                step(
                    "xlide_search_modules",
                    {"file_path": "${fixture}", "query": "AddNums = a + b"},
                ),
                step(
                    "xlide_edit_module",
                    {"file_path": "${fixture}", "module_name": "Helpers",
                     "expected_content_token": "${step[0].content_tokens.Helpers}",
                     "edits": [
                         {"start_line": "${step[0].matches[0].line}",
                          "end_line": "${step[0].matches[0].line}",
                          "replacement": "    AddNums = a * b"},
                     ]},
                ),
            ],
            [{"path": "applied", "equals": True},
             {"path": "diff", "contains": "+    AddNums = a * b"}],
        )
    )
    out.append(
        case(
            "search-modules.pages-through-matches",
            "A broad search reports the full match count and a next offset, so callers "
            "can reach matches after the first page.",
            "workbook",
            [
                step(
                    "xlide_search_modules",
                    {"file_path": "${fixture}", "query": "AddNums", "max_results": 1},
                ),
                step(
                    "xlide_search_modules",
                    {"file_path": "${fixture}", "query": "AddNums", "max_results": 1,
                     "offset": "${step[0].next_offset}"},
                ),
            ],
            [{"path": "match_count", "equals": 1},
             {"path": "total_match_count", "equals": 2},
             {"path": "offset", "equals": 1},
             {"path": "next_offset", "type": "null"},
             {"path": "matches[0].line", "equals": 4}],
        )
    )

    # ---------------------------------------------------------------- writing
    out.append(
        case(
            "edit-module.uses-selected-lines-and-a-token",
            "Several small edits use original line numbers. A preview returns the unchanged "
            "token, which still guards the following save.",
            "workbook",
            [
                step(
                    "xlide_read_module",
                    {"file_path": "${fixture}", "module_name": "Helpers",
                     "line_ranges": [[3, 4], [7, 10]]},
                ),
                step(
                    "xlide_edit_module",
                    {"file_path": "${fixture}", "module_name": "Helpers",
                     "expected_content_token": "${step[0].content_token}",
                     "preview_only": True,
                     "edits": [
                         {"start_line": 4, "end_line": 4,
                          "replacement": "    AddNums = a * b"},
                         {"start_line": 10, "end_line": 10,
                          "replacement": '    Debug.Print "hi " & who'},
                     ]},
                ),
                step(
                    "xlide_edit_module",
                    {"file_path": "${fixture}", "module_name": "Helpers",
                     "expected_content_token": "${step[1].content_token}",
                     "edits": [
                         {"start_line": 4, "end_line": 4,
                          "replacement": "    AddNums = a * b"},
                         {"start_line": 10, "end_line": 10,
                          "replacement": '    Debug.Print "hi " & who'},
                     ]},
                ),
            ],
            [{"path": "edits_applied", "equals": 2},
             {"path": "diff", "contains": "+    AddNums = a * b"}],
        )
    )
    out.append(
        case(
            "write-module.round-trips-and-reissues-the-token",
            "A write answers with the token of what it wrote, so the next write can be "
            "guarded without a second read.",
            "workbook",
            [
                step(
                    "xlide_read_module",
                    {"file_path": "${fixture}", "module_name": "Helpers"},
                ),
                step(
                    "xlide_write_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Helpers",
                        "source": HELPERS.replace("a + b", "a + b + 1"),
                        "expected_content_token": "${step[0].content_token}",
                    },
                ),
                step(
                    "xlide_read_module",
                    {"file_path": "${fixture}", "module_name": "Helpers"},
                ),
            ],
            [
                {"path": "source", "contains": "a + b + 1"},
                {"path": "content_token", "equals": "${step[1].content_token}"},
            ],
        )
    )
    out.append(
        case(
            "write-module.identical-source-skips-save",
            "A full module read preserves its final newline, and writing that source back "
            "does not rewrite the Office file.",
            "workbook",
            [
                step(
                    "xlide_read_module",
                    {"file_path": "${fixture}", "module_name": "Helpers"},
                ),
                step(
                    "xlide_write_module",
                    {"file_path": "${fixture}", "module_name": "Helpers",
                     "source": "${step[0].source}",
                     "expected_content_token": "${step[0].content_token}"},
                ),
            ],
            [{"path": "changed", "equals": False},
             {"path": "saved", "equals": False},
             {"path": "diff", "equals": "(no change)"},
             {"path": "content_token", "equals": "${step[0].content_token}"}],
        )
    )
    out.append(
        case(
            "write-module.reports-the-diff-of-what-landed",
            "The diff is taken against the module read back after saving, not against the "
            "source that was sent. That is what makes it evidence rather than an echo: a "
            "container that stored something other than what it was given shows here.",
            "workbook",
            [
                step(
                    "xlide_write_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Helpers",
                        "source": HELPERS.replace("a + b", "a + b + 1"),
                    },
                )
            ],
            [
                {"path": "diff", "contains": "-    AddNums = a + b"},
                {"path": "diff", "contains": "+    AddNums = a + b + 1"},
                {"path": "lines_added", "equals": 1},
                {"path": "lines_removed", "equals": 1},
            ],
        )
    )
    out.append(
        case(
            "write-module.refuses-a-stale-token",
            "The guard that stops one writer discarding another's change. A token from a "
            "read that something else has since overtaken must refuse, and the refusal has "
            "to hand back the current token so the caller can recover in one step.",
            "workbook",
            [
                step(
                    "xlide_read_module",
                    {"file_path": "${fixture}", "module_name": "Helpers"},
                ),
                step(
                    "xlide_write_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Helpers",
                        "source": HELPERS + "' someone else got here first" + CRLF,
                        "expected_content_token": "${step[0].content_token}",
                    },
                ),
                step(
                    "xlide_write_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Helpers",
                        "source": HELPERS + "' my edit" + CRLF,
                        "expected_content_token": "${step[0].content_token}",
                    },
                    error_contains="xlide1:",
                ),
            ],
        )
    )
    out.append(
        case(
            "write-module.creates-what-is-missing",
            "Creating a module is a write with no token, not a separate tool.",
            "workbook",
            [
                step(
                    "xlide_write_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Fresh",
                        "source": "Option Explicit" + CRLF,
                    },
                )
            ],
            [
                {"path": "created", "equals": True},
                {"path": "kind", "equals": "standard"},
                {"path": "saved", "equals": True},
            ],
        )
    )
    out.append(
        case(
            "write-module.creates-a-class-on-request",
            "Class modules are created through the same tool, by kind.",
            "workbook",
            [
                step(
                    "xlide_write_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Widget",
                        "source": "Option Explicit" + CRLF,
                        "kind": "class",
                    },
                )
            ],
            [{"path": "created", "equals": True}, {"path": "kind", "equals": "class"}],
        )
    )
    out.append(
        case(
            "write-module.refuses-an-invalid-name",
            "A name VBA cannot carry is refused before the file is touched.",
            "workbook",
            [
                step(
                    "xlide_write_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "1Bad",
                        "source": "Option Explicit" + CRLF,
                    },
                    error_contains="not a valid module name",
                )
            ],
        )
    )
    out.append(
        case(
            "write-module.refuses-a-reserved-word",
            "A module cannot be called Sub, whatever the caller intended.",
            "workbook",
            [
                step(
                    "xlide_write_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Sub",
                        "source": "Option Explicit" + CRLF,
                    },
                    error_contains="reserved word",
                )
            ],
        )
    )
    out.append(
        case(
            "rename-module.refuses-a-document-module",
            "The host owns ThisWorkbook and recreates it by name. A renamed one leaves the "
            "project no longer matching its file.",
            "workbook",
            [
                step(
                    "xlide_rename_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "ThisWorkbook",
                        "new_name": "Renamed",
                    },
                    error_contains="document module",
                )
            ],
        )
    )
    out.append(
        case(
            "delete-module.refuses-a-document-module",
            "Deleting one is the same category error as renaming it.",
            "workbook",
            [
                step(
                    "xlide_delete_module",
                    {"file_path": "${fixture}", "module_name": "ThisWorkbook"},
                    error_contains="document module",
                )
            ],
        )
    )
    out.append(
        case(
            "rename-module.refuses-a-name-that-collides-without-case",
            "VBA compares without case, so Helpers and HELPERS are one name.",
            "workbook",
            [
                step(
                    "xlide_rename_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Helpers",
                        "new_name": "HELPERS",
                    },
                    error_contains="already exists",
                )
            ],
        )
    )
    out.append(
        case(
            "delete-module.removes-it",
            "A delete is reported by name, with what it cost.",
            "workbook",
            [
                step(
                    "xlide_delete_module",
                    {"file_path": "${fixture}", "module_name": "Helpers"},
                ),
                step("xlide_list_modules", {"file_path": "${fixture}"}),
            ],
            [{"path": "modules", "not_contains": "Helpers"}],
        )
    )

    # --------------------------------------------------------------- analysis
    out.append(
        case(
            "analyze.reports-a-clean-file-as-clean",
            "The build gate is only usable if a clean file comes back clean.",
            "workbook",
            [step("xlide_analyze", {"file_path": "${fixture}"})],
            [
                {"path": "counts.error", "equals": 0},
                {"path": "verdict", "equals": "clean"},
            ],
        )
    )
    out.append(
        case(
            "analyze.positions-match-what-a-read-returns",
            "The most consequential rule in the whole surface. Analysis measures a source "
            "that carries the attribute header; a read strips it. An implementation that "
            "does not shift the position reports every diagnostic one line late, and an "
            "agent acting on it edits the wrong line.",
            "workbook",
            [
                step(
                    "xlide_write_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Broken",
                        "source": BROKEN,
                    },
                ),
                step(
                    "xlide_analyze",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Broken",
                        "min_severity": "error",
                    },
                ),
            ],
            [
                {"path": "problems", "at_least": 1},
                {"path": "problems[0].severity", "equals": "error"},
                {"path": "problems[0].line", "equals": 5},
                {"path": "problems[0].text", "contains": "not a number"},
                {"path": "verdict", "equals": "errors found"},
            ],
        )
    )
    out.append(
        case(
            "analyze.counts-stay-project-wide-when-a-module-is-named",
            "Narrowing the report must not hide from the agent that the file is not clean.",
            "workbook",
            [
                step(
                    "xlide_write_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Broken",
                        "source": BROKEN,
                    },
                ),
                step(
                    "xlide_analyze",
                    {"file_path": "${fixture}", "module_name": "Helpers"},
                ),
            ],
            [
                {"path": "counts.error", "at_least": 1},
                {"path": "verdict", "equals": "errors found"},
            ],
        )
    )
    out.append(
        case(
            "analyze.pages-through-findings",
            "A bounded analysis result reaches later findings without changing the "
            "project-wide severity counts.",
            "workbook",
            [
                step(
                    "xlide_write_module",
                    {"file_path": "${fixture}", "module_name": "Broken",
                     "source": TWO_ERRORS},
                ),
                step(
                    "xlide_analyze",
                    {"file_path": "${fixture}", "module_name": "Broken",
                     "min_severity": "error", "max_results": 1},
                ),
                step(
                    "xlide_analyze",
                    {"file_path": "${fixture}", "module_name": "Broken",
                     "min_severity": "error", "max_results": 1,
                     "offset": "${step[1].next_offset}"},
                ),
            ],
            [{"path": "matching_count", "at_least": 2},
             {"path": "offset", "equals": 1},
             {"path": "problems", "at_least": 1}],
        )
    )
    out.append(
        case(
            "analyze-source.needs-no-file",
            "Checking generated code before writing it costs nothing and catches the compile "
            "errors that would otherwise surface in front of the user.",
            None,
            [step("xlide_analyze_source", {"source": BROKEN, "host": "excel"})],
            [
                {"path": "verdict", "equals": "errors found"},
                {"path": "counts.error", "at_least": 1},
            ],
        )
    )
    out.append(
        case(
            "analyze-source.pages-through-findings",
            "A draft source with many findings can be inspected a page at a time.",
            None,
            [
                step("xlide_analyze_source", {"source": TWO_ERRORS, "max_results": 1}),
                step(
                    "xlide_analyze_source",
                    {"source": TWO_ERRORS, "max_results": 1,
                     "offset": "${step[0].next_offset}"},
                ),
            ],
            [{"path": "matching_count", "at_least": 2},
             {"path": "offset", "equals": 1},
             {"path": "problems", "at_least": 1}],
        )
    )
    out.append(
        case(
            "analyze-source.against-a-project-resolves-its-calls",
            "A draft module that calls into the project must resolve against it, or every "
            "check of new code drowns in names it cannot see.",
            "workbook",
            [
                step(
                    "xlide_analyze_source",
                    {
                        "source": CRLF.join(
                            [
                                "Option Explicit",
                                "",
                                "Public Sub Use()",
                                "    Debug.Print AddNums(1, 2)",
                                "End Sub",
                                "",
                            ]
                        ),
                        "module_name": "Draft",
                        "file_path": "${fixture}",
                    },
                )
            ],
            [
                {"path": "counts.error", "equals": 0},
                {"path": "host", "equals": "excel"},
            ],
        )
    )
    out.append(
        case(
            "analyze.refuses-an-unknown-host",
            "Only the four hosts have object models here, and a typo must not silently fall "
            "back to analyzing against nothing.",
            None,
            [
                step(
                    "xlide_analyze_source",
                    {"source": "Sub A()" + CRLF + "End Sub" + CRLF, "host": "outlook"},
                    error_contains="not a host",
                )
            ],
        )
    )

    # ------------------------------------------------------------- discovery
    out.append(
        case(
            "list-projects.explains-what-it-cannot-open",
            "A file left silently out of a listing sends the user looking for it. A .xlsx "
            "is listed, marked unreadable, and told why.",
            "plain_workbook",
            [step("xlide_list_projects", {})],
            [
                {"path": "files", "at_least": 1},
                {"path": "files", "contains": "no VBA project by design"},
                {"path": "files", "contains": "\"readable\": false"},
            ],
        )
    )
    out.append(
        case(
            "list-projects.offset-past-last-page-is-empty",
            "An offset beyond the last file returns an empty page and the total count.",
            "workbook",
            [
                step("xlide_list_projects", {"max_results": 1}),
                step(
                    "xlide_list_projects",
                    {"max_results": 1, "offset": "${step[0].count}"},
                ),
            ],
            [{"path": "count", "equals": 1},
             {"path": "files", "equals": []},
             {"path": "next_offset", "type": "null"}],
        )
    )
    out.append(
        case(
            "project-info.reaches-power-query-in-a-file-with-no-macros",
            "A workbook with no VBA can still be doing all of its work in Power Query.",
            "plain_workbook",
            [step("xlide_project_info", {"file_path": "${fixture}"})],
            [
                {"path": "vba_readable", "equals": False},
                {"path": "power_query.count", "equals": 1},
                {"path": "sheets", "at_least": 1},
            ],
        )
    )
    out.append(
        case(
            "create-project.never-overwrites",
            "Creating over an existing file would destroy work with no undo.",
            "workbook",
            [
                step(
                    "xlide_create_project",
                    {"file_path": "${fixture}"},
                    error_contains="already exists",
                )
            ],
        )
    )

    # ------------------------------------------------------------------ cells
    out.append(
        case(
            "cells.round-trip-values-and-formulas",
            "A formula is stored as typed and read back as typed, whatever prefix the file "
            "format requires in between.",
            "plain_workbook",
            [
                step(
                    "xlide_write_cells",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Sheet1",
                        "start_cell": "A1",
                        "data": [[1], [2], ["=SUM(A1:A2)"], ["=XLOOKUP(1,A1:A2,A1:A2)"]],
                    },
                ),
                step(
                    "xlide_read_cells",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Sheet1",
                        "cell_range": "A1:A4",
                        "include": "both",
                    },
                ),
            ],
            [
                {"path": "values[0][0]", "equals": 1},
                {"path": "formulas[2][0]", "equals": "=SUM(A1:A2)"},
                {"path": "formulas[3][0]", "equals": "=XLOOKUP(1,A1:A2,A1:A2)"},
                {"path": "values[2][0]", "type": "null"},
            ],
        )
    )
    out.append(
        case(
            "cells.a-write-never-claims-a-result",
            "Nothing here calculates. A result Excel has not produced must not be reported "
            "as though it had.",
            "plain_workbook",
            [
                step(
                    "xlide_write_cells",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Sheet1",
                        "start_cell": "A1",
                        "data": [["=1+1"]],
                    },
                )
            ],
            [
                {"path": "recalculated", "equals": False},
                {"path": "saved", "equals": True},
            ],
        )
    )
    out.append(
        case(
            "cells.report-what-was-overwritten",
            "Overwriting data is the user's decision. An explicit flag is required, and "
            "the result says what it displaced.",
            "plain_workbook",
            [
                step(
                    "xlide_write_cells",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Sheet1",
                        "start_cell": "A1",
                        "data": [["first"], ["=1+1"]],
                    },
                ),
                step(
                    "xlide_write_cells",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Sheet1",
                        "start_cell": "A1",
                        "data": [["second"], ["third"]],
                        "allow_overwrite": True,
                    },
                ),
            ],
            [
                {"path": "cells_overwritten", "equals": 2},
                {"path": "formulas_replaced", "equals": 1},
            ],
        )
    )
    out.append(
        case(
            "cells.refuse-an-unapproved-overwrite",
            "An occupied cell or formula is never replaced before the caller explicitly "
            "allows it after asking the user.",
            "plain_workbook",
            [
                step(
                    "xlide_write_cells",
                    {"file_path": "${fixture}", "sheet": "Sheet1", "start_cell": "A1",
                     "data": [["first"]]},
                ),
                step(
                    "xlide_write_cells",
                    {"file_path": "${fixture}", "sheet": "Sheet1", "start_cell": "A1",
                     "data": [["second"]]},
                    error_contains="allow_overwrite=true",
                ),
            ],
        )
    )
    out.append(
        case(
            "cells.unknown-sheet-names-the-ones-that-exist",
            "The same courtesy a missing module gets.",
            "plain_workbook",
            [
                step(
                    "xlide_read_cells",
                    {"file_path": "${fixture}", "sheet": "Nope", "cell_range": "A1"},
                    error_contains="Sheet1",
                )
            ],
        )
    )

    # ------------------------------------------------------------ power query
    out.append(
        case(
            "power-query.read-and-write",
            "M is code, edited the way VBA is.",
            "plain_workbook",
            [
                step(
                    "xlide_write_query",
                    {
                        "file_path": "${fixture}",
                        "action": "set",
                        "query_name": "Numbers",
                        "formula": "let Source = {1..20} in Source",
                    },
                ),
                step(
                    "xlide_read_query",
                    {"file_path": "${fixture}", "query_name": "numbers"},
                ),
            ],
            [
                {"path": "query", "equals": "Numbers"},
                {"path": "formula", "contains": "{1..20}"},
            ],
        )
    )
    out.append(
        case(
            "power-query.list-pages-reach-later-queries",
            "A bounded query list can return a later query on the next page.",
            "plain_workbook",
            [
                step(
                    "xlide_write_query",
                    {"file_path": "${fixture}", "action": "set",
                     "query_name": "Totals", "formula": "let Source = 1 in Source"},
                ),
                step(
                    "xlide_list_queries",
                    {"file_path": "${fixture}", "max_results": 1},
                ),
                step(
                    "xlide_list_queries",
                    {"file_path": "${fixture}", "max_results": 1,
                     "offset": "${step[1].next_offset}"},
                ),
            ],
            [{"path": "count", "equals": 2},
             {"path": "queries[0].name", "equals": "Totals"},
             {"path": "next_offset", "type": "null"}],
        )
    )
    out.append(
        case(
            "power-query.reads-a-formula-slice-with-a-whole-query-token",
            "A long M formula can be read by line without losing the token that guards "
            "the whole query.",
            "plain_workbook",
            [
                step(
                    "xlide_write_query",
                    {"file_path": "${fixture}", "action": "set",
                     "query_name": "Numbers",
                     "formula": "let\n    Source = {1..10}\nin\n    Source"},
                ),
                step(
                    "xlide_read_query",
                    {"file_path": "${fixture}", "query_name": "Numbers",
                     "start_line": 2, "end_line": 2},
                ),
            ],
            [{"path": "formula", "equals": "    Source = {1..10}"},
             {"path": "total_lines", "equals": 4},
             {"path": "content_token", "type": "string"}],
        )
    )
    out.append(
        case(
            "power-query.refuses-a-stale-token",
            "A query edit refuses to replace M that changed after the caller read it.",
            "plain_workbook",
            [
                step(
                    "xlide_read_query",
                    {"file_path": "${fixture}", "query_name": "Numbers"},
                ),
                step(
                    "xlide_write_query",
                    {"file_path": "${fixture}", "action": "set",
                     "query_name": "Numbers", "formula": "let Source = {1..20} in Source",
                     "expected_content_token": "${step[0].content_token}"},
                ),
                step(
                    "xlide_write_query",
                    {"file_path": "${fixture}", "action": "set",
                     "query_name": "Numbers", "formula": "let Source = {1..30} in Source",
                     "expected_content_token": "${step[0].content_token}"},
                    error_contains="changed since it was read",
                ),
            ],
        )
    )
    out.append(
        case(
            "power-query.a-query-loading-nowhere-has-no-refresh-settings",
            "Refresh settings belong to a connection, and a query that loads nowhere has "
            "none. An implementation that treats this as an error fails on the common case.",
            "plain_workbook",
            [
                step(
                    "xlide_read_query",
                    {"file_path": "${fixture}", "query_name": "Numbers"},
                )
            ],
            [{"path": "refresh_note", "contains": "loads nowhere"}],
        )
    )
    out.append(
        case(
            "power-query.refused-on-another-host",
            "Power Query is an Excel feature. A Word file asking for it gets a refusal that "
            "names the host, not an empty list that reads as 'this document has no queries'.",
            "word_document",
            [
                step(
                    "xlide_list_queries",
                    {"file_path": "${fixture}"},
                    error_contains="Excel packages",
                )
            ],
        )
    )

    # -------------------------------------------------------------- disk sync
    out.append(
        case(
            "export.previews-before-it-writes",
            "An export that silently overwrote a folder of reviewed files would lose the "
            "diff before anyone noticed.",
            "workbook",
            [
                step(
                    "xlide_export_modules",
                    {"file_path": "${fixture}", "export_folder": "${folder:vba}"},
                )
            ],
            [{"path": "applied", "equals": False}, {"path": "plan", "at_least": 1}],
        )
    )
    out.append(
        case(
            "export.unchanged-files-are-not-rewritten",
            "Applying an export twice reports zero files written the second time.",
            "workbook",
            [
                step(
                    "xlide_export_modules",
                    {"file_path": "${fixture}", "export_folder": "${folder:vba}",
                     "apply": True},
                ),
                step(
                    "xlide_export_modules",
                    {"file_path": "${fixture}", "export_folder": "${folder:vba}",
                     "apply": True},
                ),
            ],
            [{"path": "files_written", "equals": 0},
             {"path": "files_unchanged", "at_least": 1}],
        )
    )
    out.append(
        case(
            "import.previews-before-it-writes",
            "The rule agents get wrong most often stated as a guard: an import reports what "
            "it would change and writes nothing, so an edited export is still only a copy "
            "until someone applies it deliberately.",
            "workbook",
            [
                step(
                    "xlide_export_modules",
                    {
                        "file_path": "${fixture}",
                        "export_folder": "${folder:vba}",
                        "apply": True,
                    },
                ),
                step(
                    "xlide_import_modules",
                    {"file_path": "${fixture}", "source_folder": "${folder:vba}"},
                ),
            ],
            [
                {"path": "applied", "equals": False},
                {"path": "plan", "at_least": 1},
            ],
        )
    )
    out.append(
        case(
            "import.identical-modules-skip-save",
            "Applying an export without edits reports no changes and does not rewrite "
            "the Office file.",
            "workbook",
            [
                step(
                    "xlide_export_modules",
                    {"file_path": "${fixture}", "export_folder": "${folder:vba}",
                     "apply": True},
                ),
                step(
                    "xlide_import_modules",
                    {"file_path": "${fixture}", "source_folder": "${folder:vba}",
                     "apply": True},
                ),
            ],
            [{"path": "applied", "equals": True},
             {"path": "modules_changed", "equals": 0},
             {"path": "saved", "equals": False}],
        )
    )

    # ----------------------------------------------------------------- access
    out.append(
        case(
            "access.a-standard-module-is-classified-standard",
            "An Access module carries no designer header, so its text cannot say whether it "
            "is a class, and Access spells the kind as a string where the package hosts give "
            "an enum. Comparing against only the enum reports every standard module in every "
            "database as a class, which then exports it as .cls and analyzes it as one.",
            "access_database",
            [step("xlide_list_modules", {"file_path": "${fixture}"})],
            [
                {"path": "host", "equals": "access"},
                {"path": "modules", "contains": '"kind": "standard"'},
            ],
        )
    )
    out.append(
        case(
            "access.a-module-round-trips",
            "Access writes into the database as the edit is made and its save takes no "
            "signature flag, so the write path that works for a package host is not the one "
            "that works here.",
            "access_database",
            [
                step(
                    "xlide_read_module",
                    {"file_path": "${fixture}", "module_name": "Helpers"},
                ),
                step(
                    "xlide_write_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Helpers",
                        "source": ACCESS_MODULE.replace("n * 2", "n * 3"),
                        "expected_content_token": "${step[0].content_token}",
                    },
                ),
                step(
                    "xlide_read_module",
                    {"file_path": "${fixture}", "module_name": "Helpers"},
                ),
            ],
            [{"path": "source", "contains": "n * 3"}],
        )
    )
    out.append(
        case(
            "access.signature-state-is-unknown-rather-than-false",
            "Access keeps its VBA in the database, not in the streams beside a "
            "vbaProject.bin where this server looks for a signature. Answering false would "
            "be a claim nothing checked.",
            "access_database",
            [step("xlide_project_info", {"file_path": "${fixture}"})],
            [{"path": "digitally_signed", "type": "null"}],
        )
    )
    out.append(
        case(
            "access.the-catalog-reads-tables-and-queries",
            "An .accdb is an application rather than a document, and its VBA is written "
            "against tables that reading the modules alone never shows.",
            "access_database",
            [step("xlide_access_catalog", {"file_path": "${fixture}", "include": "tables"})],
            [
                {"path": "tables", "contains": '"name": "Orders"'},
                {"path": "tables", "not_contains": "MSys"},
            ],
        )
    )
    out.append(
        case(
            "access.saved-query-sql-can-be-read-in-character-pages",
            "A long saved query needs a bounded read that returns its SQL without "
            "discarding the rest of the text.",
            "access_database",
            [step(
                "xlide_read_access_query",
                {"file_path": "${fixture}", "query_name": "AllOrders", "max_chars": 6},
            )],
            [
                {"path": "sql", "equals": "SELECT"},
                {"path": "next_offset", "equals": 6},
                {"path": "content_token", "starts_with": "xlide1:"},
            ],
        )
    )

    out.append(
        case(
            "access.reports-are-listed-beside-forms",
            "Access keeps reports in a collection of their own. A reader that calls forms() "
            "alone reports every report in every database as not existing, and an agent then "
            "tells the user their database has none.",
            "access_designs",
            [step("xlide_list_forms", {"file_path": "${fixture}"})],
            [
                {"path": "count", "equals": 2},
                {"path": "forms", "contains": '"design": "report"'},
                {"path": "forms", "contains": '"design": "form"'},
                {"path": "geometry_unit", "equals": "twips"},
            ],
        )
    )
    out.append(
        case(
            "access.a-design-names-the-sections-a-control-can-go-in",
            "A control on an Access design lives in a band. Without the band names an agent "
            "has to guess one, and a wrong guess is only refused after the call.",
            "access_designs",
            [step("xlide_read_form", {"file_path": "${fixture}", "form_name": "Monthly"})],
            [
                {"path": "design", "equals": "report"},
                {"path": "sections", "contains": "PageHeaderSection"},
            ],
        )
    )
    out.append(
        case(
            "access.unnamed-properties-are-counted-not-listed",
            "An Access design stores more property ids than the library can name: 22 of a "
            "bare form's 29. Listing `Unidentified314: 4` beside `Caption` buries what a "
            "reader came for, and hiding them without saying so would be a different lie.",
            "access_designs",
            [step("xlide_read_form", {"file_path": "${fixture}", "form_name": "Summary"})],
            [
                {"path": "properties", "not_contains": "Unidentified"},
                {"path": "properties._unnamed_property_count", "at_least": 1},
            ],
        )
    )

    # ------------------------------------------------------------------- vb6
    out.append(
        case(
            "vb6.a-form-reads-as-code-not-as-markup",
            "A VB6 form keeps a designer block ahead of its attributes. It is what VB draws "
            "the form from rather than something to edit, and a reader that hands it over as "
            "source invites an edit that stops the project loading.",
            "vb6_project",
            [step("xlide_read_module", {"file_path": "${fixture}", "module_name": "Form1"})],
            [
                {"path": "kind", "equals": "userform"},
                {"path": "source", "starts_with": "Option Explicit"},
                {"path": "source", "not_contains": "Begin VB.Form"},
                {"path": "source", "contains": "Private Sub Form_Load"},
            ],
        )
    )
    out.append(
        case(
            "vb6.analysis-resolves-across-the-project",
            "The thing a file tool cannot do. Form_Load calls AddNums, which lives in another "
            "file; analyzed one file at a time it is an undefined name.",
            "vb6_project",
            [step("xlide_analyze", {"file_path": "${fixture}"})],
            [
                {"path": "host", "equals": "vb6"},
                {"path": "counts.error", "equals": 0},
            ],
        )
    )
    out.append(
        case(
            "vb6.a-rename-moves-the-name-the-file-and-the-manifest",
            "VB6 keeps a module's name in three places: the manifest line, the file name and "
            "the VB_Name attribute. Moving one without the others leaves a project that will "
            "not load.",
            "vb6_project",
            [
                step(
                    "xlide_rename_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Helpers",
                        "new_name": "Tools",
                    },
                ),
                step("xlide_list_modules", {"file_path": "${fixture}"}),
            ],
            [
                {"path": "modules", "contains": "Tools"},
                {"path": "modules", "not_contains": "Helpers"},
            ],
        )
    )

    out.append(
        case(
            "power-query.a-query-loads-onto-a-sheet-and-comes-off-again",
            "Loading needs the column names, because the connection has to name them and "
            "knowing them means running the query, which nothing here does. Excel settles "
            "them against the real result on the first refresh.",
            "plain_workbook",
            [
                step(
                    "xlide_write_query",
                    {
                        "file_path": "${fixture}",
                        "action": "load",
                        "query_name": "Numbers",
                        "columns": ["Value"],
                        "cell": "A1",
                    },
                ),
                step(
                    "xlide_read_query",
                    {"file_path": "${fixture}", "query_name": "Numbers"},
                ),
            ],
            [
                {"path": "load_target", "equals": "table"},
                # A loaded query has a connection, and therefore refresh settings.
                {"path": "refresh", "type": "object"},
            ],
        )
    )
    out.append(
        case(
            "power-query.load-without-column-names-is-refused",
            "A connection with no columns is one Excel cannot refresh. Guessing them here "
            "would be inventing data, so the caller is asked for what it expects.",
            "plain_workbook",
            [
                step(
                    "xlide_write_query",
                    {
                        "file_path": "${fixture}",
                        "action": "load",
                        "query_name": "Numbers",
                    },
                    error_contains="columns is required",
                )
            ],
        )
    )

    # ------------------------------------------------------- the other halves
    out.append(
        case(
            "power-query.removing-a-loaded-query-takes-its-plumbing",
            "A query loaded onto a sheet is four things: the definition, a connection, a "
            "query table and the table itself. Removing only the definition leaves a "
            "connection pointing at a query that no longer exists, which Excel meets on the "
            "next refresh rather than on open, so nothing says so at the time.",
            "loaded_query",
            [
                step(
                    "xlide_write_query",
                    {
                        "file_path": "${fixture}",
                        "action": "remove",
                        "query_name": "Numbers",
                    },
                )
            ],
            [{"path": "unloaded_from_sheet", "equals": True}],
        )
    )
    out.append(
        case(
            "modules.deleting-one-warns-about-the-buttons-that-called-it",
            "Nothing rewrites an OnAction, so a button keeps naming a procedure that has "
            "gone and the user finds out by clicking it. Deleting such a module is a "
            "legitimate thing to do, so this warns rather than refusing.",
            "shapes_workbook",
            [
                step(
                    "xlide_delete_module",
                    {"file_path": "${fixture}", "module_name": "Module1"},
                )
            ],
            [
                {"path": "shapes_now_calling_nothing", "at_least": 2},
                {"path": "warning", "contains": "xlide_set_shape_macro"},
            ],
        )
    )

    # -------------------------------------------------------------- form life
    out.append(
        case(
            "forms.a-userforms-module-is-not-a-class",
            "A UserForm's module is a class as far as its text goes; what makes it a form is "
            "the designer storage beside it. Reading the kind from the text alone calls every "
            "form a class, and a class is a thing this server will happily rename.",
            "workbook_with_a_form",
            [step("xlide_list_modules", {"file_path": "${fixture}"})],
            [{"path": "modules", "contains": '"kind": "userform"'}],
        )
    )
    out.append(
        case(
            "forms.control-pages-reach-later-controls",
            "A form read with a one-control page gives a next offset that reaches the "
            "next control.",
            "workbook_with_a_form",
            [
                step(
                    "xlide_edit_form",
                    {"file_path": "${fixture}", "form_name": "Wizard",
                     "action": "add_control", "control_name": "Cancel",
                     "control_type": "CommandButton"},
                ),
                step(
                    "xlide_read_form",
                    {"file_path": "${fixture}", "form_name": "Wizard",
                     "max_controls": 1},
                ),
                step(
                    "xlide_read_form",
                    {"file_path": "${fixture}", "form_name": "Wizard",
                     "max_controls": 1, "offset": "${step[1].next_offset}"},
                ),
            ],
            [{"path": "control_count", "equals": 2},
             {"path": "controls[0].name", "equals": "Cancel"},
             {"path": "next_offset", "type": "null"}],
        )
    )
    out.append(
        case(
            "forms.form-pages-reach-later-designs",
            "A large form list can be read in pages without hiding later designs.",
            "workbook_with_a_form",
            [
                step(
                    "xlide_manage_form",
                    {"file_path": "${fixture}", "action": "create", "form_name": "Second"},
                ),
                step(
                    "xlide_list_forms",
                    {"file_path": "${fixture}", "max_results": 1},
                ),
                step(
                    "xlide_list_forms",
                    {"file_path": "${fixture}", "max_results": 1,
                     "offset": "${step[1].next_offset}"},
                ),
            ],
            [{"path": "count", "equals": 2},
             {"path": "forms[0].name", "equals": "Second"},
             {"path": "next_offset", "type": "null"}],
        )
    )
    out.append(
        case(
            "forms.renaming-a-userforms-module-is-refused",
            "Renaming only the module leaves a storage with no module, which the host does "
            "not show, and a module with no storage, which is a class. The form has silently "
            "gone and the file still opens, so nothing tells the user.",
            "workbook_with_a_form",
            [
                step(
                    "xlide_rename_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Wizard",
                        "new_name": "Renamed",
                    },
                    error_contains="design",
                )
            ],
        )
    )
    out.append(
        case(
            "forms.deleting-a-userforms-module-is-refused",
            "Deleting only the module leaves the designer storage behind entirely, with the "
            "same silent result.",
            "workbook_with_a_form",
            [
                step(
                    "xlide_delete_module",
                    {"file_path": "${fixture}", "module_name": "Wizard"},
                    error_contains="orphaned",
                )
            ],
        )
    )
    out.append(
        case(
            "forms.creating-one-writes-both-halves",
            "A module with no storage is a class rather than a form, which is why creating a "
            "form is its own tool rather than a write of an empty module.",
            "workbook",
            [
                step(
                    "xlide_manage_form",
                    {
                        "file_path": "${fixture}",
                        "action": "create",
                        "form_name": "Setup",
                        "caption": "Set it up",
                    },
                ),
                step("xlide_list_modules", {"file_path": "${fixture}"}),
            ],
            [{"path": "modules", "contains": '"name": "Setup"'},
             {"path": "modules", "contains": '"kind": "userform"'}],
        )
    )
    out.append(
        case(
            "forms.an-access-design-renames-with-its-code",
            "Access moves the design and its module together, which is why renaming is "
            "allowed there and refused for a UserForm. The same operation is not the same "
            "operation on every host.",
            "access_designs",
            [
                step(
                    "xlide_manage_form",
                    {
                        "file_path": "${fixture}",
                        "action": "rename",
                        "form_name": "Summary",
                        "new_name": "Totals",
                    },
                ),
                step("xlide_list_modules", {"file_path": "${fixture}"}),
            ],
            [
                {"path": "modules", "contains": "Form_Totals"},
                {"path": "modules", "not_contains": "Form_Summary"},
            ],
        )
    )

    # ----------------------------------------------------------------- shapes
    out.append(
        case(
            "shapes.a-button-carries-the-macro-it-runs",
            "The link an agent is usually actually after. A button on a sheet starts the "
            "automation, and nothing else in the surface shows that a Sub is reachable from "
            "one; an agent renaming that Sub has no way to know an OnAction names it, "
            "because nothing rewrites an OnAction.",
            "shapes_workbook",
            [step("xlide_list_shapes", {"file_path": "${fixture}"})],
            [
                {"path": "shape_count", "equals": 3},
                {"path": "macros_run_by_shapes", "at_least": 2},
                {"path": "macros_run_by_shapes", "contains": "Module1.DoTheThing"},
                {"path": "sheets[0].shapes", "contains": '"kind": "button"'},
                {"path": "sheets[0].shapes", "contains": '"cells": "B2:C3"'},
            ],
        )
    )
    out.append(
        case(
            "shapes.a-visible-control-is-not-reported-hidden",
            "Excel marks the DrawingML twin of every form control hidden, visible or not. "
            "Reading that flag off the twin reports every button on every sheet as hidden, "
            "which is worse than not reporting it at all; the VML style is the answer.",
            "shapes_workbook",
            [step("xlide_list_shapes", {"file_path": "${fixture}"})],
            [{"path": "sheets[0].shapes", "not_contains": '"hidden": true'}],
        )
    )
    out.append(
        case(
            "shapes.a-check-box-carries-its-linked-cell-and-no-macro",
            "A control that runs nothing must not be given a macro, and the cell it writes "
            "to is how a reader works out what it is for.",
            "shapes_workbook",
            [step("xlide_list_shapes", {"file_path": "${fixture}", "sheet": "controls"})],
            [
                {"path": "sheets[0].sheet", "equals": "Controls"},
                {"path": "sheets[0].shapes", "contains": '"linked_cell": "$D$6"'},
                {"path": "sheets[0].shapes", "contains": '"kind": "checkBox"'},
            ],
        )
    )
    out.append(
        case(
            "shapes.sheet-pages-reach-later-shapes",
            "A drawing layer with several shapes returns a next offset for one sheet.",
            "shapes_workbook",
            [
                step(
                    "xlide_list_shapes",
                    {"file_path": "${fixture}", "sheet": "Controls",
                     "max_results": 1},
                ),
                step(
                    "xlide_list_shapes",
                    {"file_path": "${fixture}", "sheet": "Controls",
                     "max_results": 1, "offset": "${step[0].next_offset}"},
                ),
            ],
            [{"path": "shape_count", "equals": 3},
             {"path": "offset", "equals": 1},
             {"path": "sheets[0].shapes", "at_least": 1},
             {"path": "next_offset", "equals": 2}],
        )
    )
    out.append(
        case(
            "shapes.offset-needs-one-sheet",
            "An offset without a sheet would ambiguously skip shapes on every sheet.",
            "shapes_workbook",
            [
                step(
                    "xlide_list_shapes",
                    {"file_path": "${fixture}", "offset": 1},
                    error_contains="Set sheet when using offset",
                ),
            ],
        )
    )

    out.append(
        case(
            "shapes.a-macro-can-be-repointed-in-every-part-that-holds-it",
            "A Forms button stores its macro twice, in its VML shape and in the sheet's "
            "controls entry, and Excel reads both. Writing one and not the other leaves a "
            "button whose behaviour depends on which copy Excel happens to trust.",
            "shapes_workbook",
            [
                step(
                    "xlide_set_shape_macro",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Controls",
                        "shape_name": "RunButton",
                        "macro": "Module1.Renamed",
                    },
                ),
                step("xlide_list_shapes", {"file_path": "${fixture}"}),
            ],
            [
                {"path": "shape_count", "equals": 3},
                {"path": "macros_run_by_shapes", "contains": "Module1.Renamed"},
            ],
        )
    )
    out.append(
        case(
            "shapes.an-empty-macro-clears-the-link",
            "Unlinking a button is a thing people do, and it is not the same as deleting it.",
            "shapes_workbook",
            [
                step(
                    "xlide_set_shape_macro",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Controls",
                        "shape_name": "GoShape",
                        "macro": "",
                    },
                ),
                step("xlide_list_shapes", {"file_path": "${fixture}"}),
            ],
            [
                {"path": "shape_count", "equals": 3},
                {"path": "macros_run_by_shapes", "not_contains": "GoShape"},
            ],
        )
    )

    # ------------------------------------------------------------- formatting
    out.append(
        case(
            "format-cells.changes-only-what-was-asked-for",
            "A tool that rebuilt a cell's whole format to set one flag would flatten every "
            "number format under a header row the first time somebody made it bold, and "
            "nothing would say so. Each cell keeps the rest of its own format.",
            "workbook",
            [
                step(
                    "xlide_format_cells",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Sheet1",
                        "cell_range": "A1",
                        "number_format": "#,##0.00",
                    },
                ),
                step(
                    "xlide_format_cells",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Sheet1",
                        "cell_range": "A1",
                        "bold": True,
                    },
                ),
            ],
            [
                {"path": "applied", "contains": "font"},
                {"path": "applied", "not_contains": "number format"},
                {"path": "saved", "equals": True},
            ],
        )
    )
    out.append(
        case(
            "format-cells.a-call-that-changes-nothing-is-refused",
            "Saving a file for no reason and reporting success is worse than saying nothing "
            "was asked for, because the caller learns nothing and the file's timestamp moves.",
            "workbook",
            [
                step(
                    "xlide_format_cells",
                    {"file_path": "${fixture}", "sheet": "Sheet1", "cell_range": "A1"},
                    error_contains="Nothing to change",
                )
            ],
        )
    )
    out.append(
        case(
            "format-cells.a-colour-is-taken-with-or-without-its-hash",
            "A calling model writes '#FF0000' about as often as 'FF0000'. Refusing one of "
            "them spends a round trip on punctuation.",
            "workbook",
            [
                step(
                    "xlide_format_cells",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Sheet1",
                        "cell_range": "A1",
                        "fill_color": "#FF0000",
                    },
                )
            ],
            [{"path": "applied", "contains": "fill"}],
        )
    )
    out.append(
        case(
            "format-cells.merge-refuses-to-discard-content-without-opt-in",
            "A merge keeps only the top-left cell. Existing values or formulas in its "
            "other cells require an explicit overwrite decision before they are cleared.",
            "workbook",
            [
                step(
                    "xlide_write_cells",
                    {
                        "file_path": "${fixture}", "sheet": "Sheet1", "start_cell": "A1",
                        "data": [["Keep", "=1+1", "Other"]],
                    },
                ),
                step(
                    "xlide_format_cells",
                    {
                        "file_path": "${fixture}", "sheet": "Sheet1", "cell_range": "A1:C1",
                        "merge": "merge",
                    },
                    error_contains="allow_overwrite=true",
                ),
                step(
                    "xlide_format_cells",
                    {
                        "file_path": "${fixture}", "sheet": "Sheet1", "cell_range": "A1:C1",
                        "merge": "merge", "allow_overwrite": True,
                    },
                ),
            ],
            [
                {"path": "cells_cleared", "equals": 2},
                {"path": "formulas_cleared", "equals": 1},
                {"path": "saved", "equals": True},
            ],
        )
    )

    # ------------------------------------------- the rest of the document surface
    out.append(
        case(
            "manage-sheet.renaming-takes-the-formulas-with-it",
            "A sheet rename that left formulas naming the old sheet produces a workbook that "
            "opens broken. The references follow, and a name with a space comes back quoted, "
            "because Excel cannot parse it otherwise.",
            "workbook",
            [
                step(
                    "xlide_manage_sheet",
                    {"file_path": "${fixture}", "action": "add", "sheet": "Data"},
                ),
                step(
                    "xlide_write_cells",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Sheet1",
                        "start_cell": "A1",
                        "data": [["=SUM(Data!A1:A5)"]],
                    },
                ),
                step(
                    "xlide_manage_sheet",
                    {
                        "file_path": "${fixture}",
                        "action": "rename",
                        "sheet": "Data",
                        "new_name": "Q1 Data",
                    },
                ),
                step(
                    "xlide_read_cells",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Sheet1",
                        "cell_range": "A1",
                        "include": "formulas",
                    },
                ),
            ],
            [{"path": "formulas[0][0]", "equals": "=SUM('Q1 Data'!A1:A5)"}],
        )
    )
    out.append(
        case(
            "manage-sheet.hiding-the-last-visible-sheet-is-refused",
            "Excel refuses to open a workbook whose sheets are all hidden. The refusal belongs "
            "where it can still be explained rather than at the point the user cannot open "
            "their own file.",
            "workbook",
            [
                step(
                    "xlide_manage_sheet",
                    {"file_path": "${fixture}", "action": "hide", "sheet": "Sheet1"},
                    error_contains="only visible sheet",
                )
            ],
        )
    )
    out.append(
        case(
            "manage-rows-columns.inserting-moves-what-is-below",
            "Every reference in the workbook moves with an inserted row, exactly as Excel does "
            "it. An implementation that inserted cells without moving references would produce "
            "a workbook whose totals silently point at the wrong rows.",
            "workbook",
            [
                step(
                    "xlide_write_cells",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Sheet1",
                        "start_cell": "A1",
                        "data": [[10], [20], ["=SUM(A1:A2)"]],
                    },
                ),
                step(
                    "xlide_manage_rows_columns",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Sheet1",
                        "action": "insert",
                        "which": "rows",
                        "first": 1,
                        "count": 2,
                    },
                ),
                step(
                    "xlide_read_cells",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Sheet1",
                        "cell_range": "A5",
                        "include": "formulas",
                    },
                ),
            ],
            [{"path": "formulas[0][0]", "equals": "=SUM(A3:A4)"}],
        )
    )
    out.append(
        case(
            "manage-validation.a-typed-out-list-is-quoted-and-a-reference-is-not",
            "Excel stores an inline dropdown as one quoted comma-separated string and a "
            "cell-driven one as a bare reference. Sending either in the other's shape gives a "
            "dropdown that is empty or shows the formula, and the workbook still opens, so "
            "nothing says it is wrong.",
            "workbook",
            [
                step(
                    "xlide_manage_validation",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Sheet1",
                        "action": "add",
                        "cell_range": "C1:C9",
                        "kind": "list",
                        "formula1": "Red,Green,Blue",
                    },
                )
            ],
            [{"path": "formula1", "equals": '"Red,Green,Blue"'}],
        )
    )
    out.append(
        case(
            "manage-conditional-format.a-rule-with-no-paint-is-refused",
            "Excel stores a rule that highlights nothing without complaint, so the caller who "
            "forgot the colour finds out only by looking. Saying so is more use than saving it.",
            "workbook",
            [
                step(
                    "xlide_manage_conditional_format",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Sheet1",
                        "action": "add",
                        "cell_range": "B2:B3",
                        "rule": "cell_is",
                        "operator": "greaterThan",
                        "value": "100",
                    },
                    error_contains="highlights nothing",
                )
            ],
        )
    )
    out.append(
        case(
            "manage-table.columns-come-from-the-header-row",
            "A table names a block so a formula can say Sales[Amount] instead of an address "
            "that breaks when rows move. The column names are the header row's, not something "
            "the caller has to repeat.",
            "workbook",
            [
                step(
                    "xlide_write_cells",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Sheet1",
                        "start_cell": "A1",
                        "data": [["Region", "Amount"], ["North", 120]],
                    },
                ),
                step(
                    "xlide_manage_table",
                    {
                        "file_path": "${fixture}",
                        "action": "add",
                        "sheet": "Sheet1",
                        "table_name": "Sales",
                        "cell_range": "A1:B2",
                    },
                ),
            ],
            [
                {"path": "columns[0]", "equals": "Region"},
                {"path": "columns[1]", "equals": "Amount"},
            ],
        )
    )

    out.append(case(
        "list-procedures.reaches-the-second-page",
        "A long module's later procedures remain reachable after a bounded first page.",
        "workbook",
        [step("xlide_list_procedures", {
            "file_path": "${fixture}", "module_name": "Helpers", "offset": 1,
            "max_results": 1,
        })],
        [
            {"path": "count", "equals": 2},
            {"path": "procedures[0].name", "equals": "Greet"},
            {"path": "next_offset", "type": "null"},
        ],
    ))

    out.append(case(
        "access-catalog.reaches-later-tables",
        "A database with system tables can list tables past the first page.",
        "access_database",
        [step("xlide_access_catalog", {
            "file_path": "${fixture}", "include": "tables", "include_system": True,
            "offset": 1, "max_results": 1,
        })],
        [
            {"path": "counts.tables", "at_least": 2},
            {"path": "tables", "at_least": 1},
            {"path": "offset", "equals": 1},
        ],
    ))

    # ------------------------------------------------------- feature list pages
    feature_pages = [
        (
            "table", "xlide_manage_table", "tables",
            [
                step("xlide_write_cells", {
                    "file_path": "${fixture}", "sheet": "Sheet1", "start_cell": "A1",
                    "data": [["First", "Second"], [1, 2]],
                }),
                step("xlide_manage_table", {
                    "file_path": "${fixture}", "action": "add", "sheet": "Sheet1",
                    "table_name": "FirstTable", "cell_range": "A1:A2",
                }),
                step("xlide_manage_table", {
                    "file_path": "${fixture}", "action": "add", "sheet": "Sheet1",
                    "table_name": "SecondTable", "cell_range": "B1:B2",
                }),
            ],
            {}, "tables[0].name", "SecondTable",
        ),
        (
            "name", "xlide_manage_name", "names",
            [
                step("xlide_manage_name", {
                    "file_path": "${fixture}", "action": "add", "name": "FirstName",
                    "refers_to": "Sheet1!$A$1",
                }),
                step("xlide_manage_name", {
                    "file_path": "${fixture}", "action": "add", "name": "SecondName",
                    "refers_to": "Sheet1!$B$1",
                }),
            ],
            {}, "names[0].name", "SecondName",
        ),
        (
            "validation", "xlide_manage_validation", "validations",
            [
                step("xlide_manage_validation", {
                    "file_path": "${fixture}", "sheet": "Sheet1", "action": "add",
                    "cell_range": reference, "formula1": "Yes,No",
                }) for reference in ("C1:C2", "D1:D2")
            ],
            {"sheet": "Sheet1"}, "validations[0].ranges[0]", "D1:D2",
        ),
        (
            "conditional-format", "xlide_manage_conditional_format", "formats",
            [
                step("xlide_manage_conditional_format", {
                    "file_path": "${fixture}", "sheet": "Sheet1", "action": "add",
                    "cell_range": reference, "value": "1", "fill_color": "FFC7CE",
                }) for reference in ("C1:C2", "D1:D2")
            ],
            {"sheet": "Sheet1"}, "formats[0].range", "D1:D2",
        ),
        (
            "hyperlink", "xlide_manage_hyperlink", "hyperlinks",
            [
                step("xlide_manage_hyperlink", {
                    "file_path": "${fixture}", "sheet": "Sheet1", "action": "add",
                    "cell_range": reference, "target": "https://example.com/" + reference,
                }) for reference in ("E1", "E2")
            ],
            {"sheet": "Sheet1"}, "hyperlinks[0].range", "E2",
        ),
        (
            "comment", "xlide_manage_comment", "comments",
            [
                step("xlide_manage_comment", {
                    "file_path": "${fixture}", "sheet": "Sheet1", "action": "set",
                    "cell": reference, "text": "Note for " + reference,
                }) for reference in ("E1", "E2")
            ],
            {"sheet": "Sheet1"}, "comments[0].cell", "E2",
        ),
    ]
    for label, tool, field, setup, filters, item_path, expected in feature_pages:
        out.append(case(
            f"manage-{label}.list-reaches-the-second-page",
            "A bounded list returns a next offset so every item remains reachable.",
            "workbook",
            [
                *setup,
                step(tool, {"file_path": "${fixture}", "max_results": 1, **filters}),
                step(tool, {"file_path": "${fixture}", "offset": 1,
                            "max_results": 1, **filters}),
            ],
            [
                {"path": "count", "equals": 2},
                {"path": "offset", "equals": 1},
                {"path": "next_offset", "type": "null"},
                {"path": field, "at_least": 1},
                {"path": item_path, "equals": expected},
            ],
        ))

    # ------------------------------------------------------------ git changes
    out.append(
        case(
            "git-changes.reports-a-modified-module-with-its-diff",
            "git diff cannot answer this: an Office file is one binary blob, so a commit "
            "that changed a line and one that replaced the project look identical. Reading "
            "the blob at the revision and diffing the VBA inside it is the only way a "
            "workbook can be reviewed at all.",
            "committed_workbook",
            [
                step(
                    "xlide_write_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Helpers",
                        "source": HELPERS.replace("a + b", "a + b + 1"),
                    },
                ),
                step("xlide_git_changes", {"file_path": "${fixture}"}),
            ],
            [
                {"path": "changed", "equals": 1},
                {"path": "changes", "contains": '"status": "modified"'},
                {"path": "changes", "contains": '"kind": "module"'},
                {"path": "changes", "contains": "AddNums = a + b + 1"},
            ],
            requires="git",
        )
    )
    out.append(
        case(
            "git-changes.reports-a-power-query-change-too",
            "A workbook's logic can move entirely in its M with no module touched. A "
            "comparison that only looked at VBA would call that commit empty, which is a "
            "wrong answer rather than a missing one.",
            "committed_workbook",
            [
                step(
                    "xlide_write_query",
                    {
                        "file_path": "${fixture}",
                        "action": "set",
                        "query_name": "Orders",
                        "formula": "let Source = {1..10} in Source",
                    },
                ),
                step("xlide_git_changes", {"file_path": "${fixture}"}),
            ],
            [
                {"path": "changed", "equals": 1},
                {"path": "changes", "contains": '"kind": "query"'},
                {"path": "changes", "contains": "let Source = {1..10} in Source"},
            ],
            requires="git",
        )
    )
    out.append(
        case(
            "git-changes.says-what-it-does-not-compare",
            "Cell values are not compared, and a reviewer who does not know that reads an "
            "empty report as an unchanged workbook. The scope travels with every answer "
            "rather than living in the documentation.",
            "committed_workbook",
            [step("xlide_git_changes", {"file_path": "${fixture}"})],
            [{"path": "covers", "contains": "cell values are not compared"}],
            requires="git",
        )
    )
    out.append(
        case(
            "git-changes.an-unchanged-file-reports-nothing",
            "The common case has to be quiet, or nobody calls it before committing.",
            "committed_workbook",
            [step("xlide_git_changes", {"file_path": "${fixture}"})],
            [
                {"path": "changed", "equals": 0},
                {"path": "verdict", "equals": "no changes"},
            ],
            requires="git",
        )
    )
    out.append(
        case(
            "git-changes.outside-a-repository-says-so",
            "There is no revision to compare against, and the refusal says what to call "
            "instead rather than leaving the agent to guess the tool is broken.",
            "workbook",
            [
                step(
                    "xlide_git_changes",
                    {"file_path": "${fixture}"},
                    error_contains="not inside a git repository",
                )
            ],
            requires="git",
        )
    )

    # ----------------------------------------------------------------- bounds
    out.append(
        case(
            "bounds.a-listing-that-stops-short-says-so",
            "A tool result is model context, and a listing that silently stops short reads "
            "as a complete answer: an agent reports the workbook has 300 modules, or that "
            "the module it was asked about does not exist. The count stays the project's, "
            "and a note says what was withheld.",
            "crowded_workbook",
            [step("xlide_list_modules", {"file_path": "${fixture}"})],
            [
                {"path": "count", "at_least": 320},
                {"path": "next_offset", "type": "number"},
                {"path": "note", "contains": "next page"},
            ],
        )
    )
    out.append(
        case(
            "bounds.module-pages-reach-past-the-bound",
            "A module after the first bounded page remains reachable by offset.",
            "crowded_workbook",
            [
                step(
                    "xlide_list_modules",
                    {"file_path": "${fixture}", "max_results": 1, "offset": 318},
                ),
                step(
                    "xlide_list_modules",
                    {"file_path": "${fixture}", "max_results": 1,
                     "offset": "${step[0].next_offset}"},
                ),
            ],
            [{"path": "modules[0].name", "equals": "Mod316"},
             {"path": "next_offset", "type": "number"}],
        )
    )
    out.append(
        case(
            "bounds.a-direct-read-is-not-bounded-by-a-listing",
            "Bounding a listing must not put anything out of reach. A module past the limit "
            "is still read by name, or the bound has hidden it rather than summarized it.",
            "crowded_workbook",
            [
                step(
                    "xlide_read_module",
                    {"file_path": "${fixture}", "module_name": "Mod319"},
                )
            ],
            [{"path": "module", "equals": "Mod319"}],
        )
    )

    out.extend(_cases_since_1_1())

    # ----------------------------------------------------------- the boundary
    out.append(
        case(
            "workspace.refuses-a-path-outside-the-roots",
            "A path argument is untrusted input. Reach is bounded by configuration, not by "
            "what the caller asks for.",
            None,
            [
                step(
                    "xlide_list_modules",
                    {"file_path": "${outside}/elsewhere.xlsm"},
                    error_contains="outside this server's workspace",
                )
            ],
        )
    )
    out.append(
        case(
            "workspace.refuses-traversal-out-of-a-root",
            "The same boundary, reached the other way.",
            "workbook",
            [
                step(
                    "xlide_list_modules",
                    {"file_path": "${fixture}/../../elsewhere.xlsm"},
                    error_contains="outside this server's workspace",
                )
            ],
        )
    )
    out.append(
        case(
            "workspace.refuses-a-vb6-module-outside-the-roots",
            "The same boundary, reached through a file: a .vbp naming a module outside the "
            "roots is refused, so neither a read nor the write after it reaches that file.",
            "vb6_project_reaching_outside",
            [
                step(
                    "xlide_project_info",
                    {"file_path": "${fixture}"},
                    error_contains="outside this server's workspace",
                )
            ],
        )
    )

    # -------------------------------------------------------- range operations
    sheet = {"file_path": "${fixture}", "sheet": "Sheet1"}
    out.append(
        case(
            "ranges.error-checks-find-numbers-stored-as-text",
            "Excel's green-triangle checks are a separate surface from formula analysis.",
            "plain_workbook",
            [
                step("xlide_write_cells", {**sheet, "start_cell": "A1", "data": [["123"]]}),
                step("xlide_check_cells", sheet),
            ],
            [{"path": "checks", "contains": "numberStoredAsText"}],
        )
    )
    out.append(
        case(
            "ranges.sort-keeps-the-header-and-orders-data",
            "Sort leaves the header and moves whole data rows, so values stay paired.",
            "plain_workbook",
            [
                step("xlide_write_cells", {**sheet, "start_cell": "A1", "data": [
                    ["Name", "Score"], ["B", 2], ["A", 1],
                ]}),
                step("xlide_sort_rows", {**sheet, "cell_range": "A1:B3",
                    "header": True, "keys": [{"column": "A"}]}),
                step("xlide_read_cells", {**sheet, "cell_range": "A1:B3"}),
            ],
            [{"path": "values", "equals": [["Name", "Score"], ["A", 1], ["B", 2]]}],
        )
    )
    out.append(
        case(
            "ranges.remove-duplicates-keeps-the-first-row",
            "Duplicate removal keeps the first occurrence and reports how many rows went.",
            "plain_workbook",
            [
                step("xlide_write_cells", {**sheet, "start_cell": "A1", "data": [
                    ["Name"], ["A"], ["A"], ["B"],
                ]}),
                step("xlide_remove_duplicates", {**sheet, "cell_range": "A1:A4",
                    "header": True}),
            ],
            [{"path": "rows_removed", "equals": 1}, {"path": "saved", "equals": True}],
        )
    )
    out.append(
        case(
            "ranges.copy-refuses-without-overwrite-approval",
            "A copy can replace destination data, so the caller must acknowledge that first.",
            "plain_workbook",
            [step("xlide_copy_cells", {**sheet, "source_range": "A1",
                "destination": "B1"}, error_contains="allow_overwrite=true")],
            [],
        )
    )
    out.append(
        case(
            "ranges.copy-moves-relative-formulas",
            "A copied formula follows its new cell, while the source stays where it was.",
            "plain_workbook",
            [
                step("xlide_write_cells", {**sheet, "start_cell": "A1", "data": [
                    [5, "=A1*2"],
                ]}),
                step("xlide_copy_cells", {**sheet, "source_range": "A1:B1",
                    "destination": "A2", "allow_overwrite": True}),
                step("xlide_read_cells", {**sheet, "cell_range": "A2:B2", "include": "both"}),
            ],
            [{"path": "formulas[0][1]", "equals": "=A2*2"}],
        )
    )
    out.append(
        case(
            "shapes.update-preserves-the-macro",
            "Moving and renaming a button keeps the macro link it already had.",
            "shapes_workbook",
            [
                step("xlide_update_shape", {"file_path": "${fixture}", "sheet": "Controls",
                    "shape_name": "RunButton", "new_name": "RunNow", "left": 42.0}),
                step("xlide_list_shapes", {"file_path": "${fixture}"}),
            ],
            [{"path": "sheets[0].shapes", "contains": "RunNow"},
             {"path": "macros_run_by_shapes", "contains": "RunNow"}],
        )
    )
    return out


def _cases_since_1_1() -> list[dict[str, Any]]:
    """What 1.1 added: files with no project, signatures, references, and the rest of
    what pyOfficeEditor 0.3 reaches. Kept together so a port can see the new work."""
    out: list[dict[str, Any]] = []
    sheet = {"file_path": "${fixture}", "sheet": "Sheet1"}

    # ------------------------------------------------ a file with no project
    out.append(
        case(
            "no-vba.the-listings-answer-empty",
            "Excel writes no vbaProject.bin into a .xlsm until its first macro exists. That "
            "is an ordinary file, and a listing that failed on it tells an agent the file is "
            "damaged.",
            "no_vba_workbook",
            [step("xlide_list_modules", {"file_path": "${fixture}"})],
            [
                {"path": "has_vba_project", "equals": False},
                {"path": "count", "equals": 0},
                {"path": "note", "contains": "has no VBA project yet"},
            ],
        )
    )
    out.append(
        case(
            "no-vba.a-named-read-says-there-is-no-project",
            "The refusal names the file's state, rather than an empty list of the modules "
            "it does not have.",
            "no_vba_workbook",
            [
                step(
                    "xlide_read_module",
                    {"file_path": "${fixture}", "module_name": "Module1"},
                    error_contains="has no VBA project yet",
                )
            ],
        )
    )
    out.append(
        case(
            "no-vba.the-first-module-brings-the-project",
            "The first module gives the file the project Excel makes for a first macro: a "
            "document module for the workbook and one for each sheet, beside the new one.",
            "no_vba_workbook",
            [
                step(
                    "xlide_write_module",
                    {"file_path": "${fixture}", "module_name": "Helpers", "source": HELPERS},
                ),
                step("xlide_list_modules", {"file_path": "${fixture}"}),
            ],
            [
                {"path": "has_vba_project", "equals": True},
                {"path": "modules", "contains": "ThisWorkbook"},
                {"path": "modules", "contains": "Sheet1"},
                {"path": "modules", "contains": "Helpers"},
            ],
        )
    )
    out.append(
        case(
            "no-vba.an-empty-excel-project-is-not-added",
            "Excel writes no project until it holds code, so an empty one added to a .xlsm "
            "would be reported and then be missing on the next read.",
            "no_vba_workbook",
            [
                step(
                    "xlide_create_project",
                    {"file_path": "${fixture}"},
                    error_contains="writes no project until it holds code",
                )
            ],
        )
    )
    out.append(
        case(
            "no-vba.access-listings-answer-empty",
            "Access does not create a VBA project until its first module, form, report or "
            "macro. An empty listing is a normal database, not a damaged one.",
            "no_vba_database",
            [step("xlide_list_modules", {"file_path": "${fixture}"})],
            [
                {"path": "has_vba_project", "equals": False},
                {"path": "count", "equals": 0},
                {"path": "note", "contains": "has no VBA project yet"},
            ],
        )
    )
    out.append(
        case(
            "no-vba.access-first-module-brings-the-project",
            "The first module gives an Access database its VBA project, which is then "
            "visible on a fresh read.",
            "no_vba_database",
            [
                step(
                    "xlide_write_module",
                    {"file_path": "${fixture}", "module_name": "Helpers", "source": ACCESS_MODULE},
                ),
                step("xlide_list_modules", {"file_path": "${fixture}"}),
            ],
            [
                {"path": "has_vba_project", "equals": True},
                {"path": "modules", "contains": "Helpers"},
            ],
        )
    )
    out.append(
        case(
            "no-vba.access-can-add-an-empty-project",
            "Access keeps an empty VBA project after one is created, so an existing "
            "database may receive that project before any module is written.",
            "no_vba_database",
            [
                step("xlide_create_project", {"file_path": "${fixture}"}),
                step("xlide_project_info", {"file_path": "${fixture}"}),
            ],
            [{"path": "has_vba_project", "equals": True}],
        )
    )

    # -------------------------------------------------------------- signatures
    out.append(
        case(
            "signature.a-part-beside-the-project-is-seen",
            "Office keeps a zip-based file's signature beside vbaProject.bin. A reader that "
            "looks only inside it calls every signed workbook unsigned.",
            "signed_workbook",
            [step("xlide_project_info", {"file_path": "${fixture}"})],
            [{"path": "digitally_signed", "equals": True}],
        )
    )
    changed = HELPERS + "' changed" + CRLF
    out.append(
        case(
            "signature.a-write-is-refused-until-the-user-agrees",
            "Saving changed code drops the signature. A warning after the save is not "
            "asking first, so the write is refused until the flag says the user agreed.",
            "signed_workbook",
            [
                step(
                    "xlide_write_module",
                    {"file_path": "${fixture}", "module_name": "Helpers", "source": changed},
                    error_contains="allow_invalidate_signature=true",
                )
            ],
        )
    )
    out.append(
        case(
            "signature.with-the-flag-the-signature-goes",
            "What Office does with changed code: the parts go, with their relationships "
            "and content types, so Excel no longer reports code as signed that is not.",
            "signed_workbook",
            [
                step(
                    "xlide_write_module",
                    {
                        "file_path": "${fixture}",
                        "module_name": "Helpers",
                        "source": changed,
                        "allow_invalidate_signature": True,
                    },
                ),
                step("xlide_project_info", {"file_path": "${fixture}"}),
            ],
            [{"path": "digitally_signed", "equals": False}],
        )
    )

    # -------------------------------------------------------------- references
    out.append(
        case(
            "references.an-office-library-is-added-by-name",
            "A reference is a GUID and a version, and a wrong one is a reference the host "
            "marks MISSING. The four Office libraries need no lookup.",
            "workbook",
            [
                step(
                    "xlide_manage_reference",
                    {"file_path": "${fixture}", "action": "add", "library": "Word"},
                ),
                step("xlide_list_references", {"file_path": "${fixture}"}),
            ],
            [{"path": "references", "contains": "{00020905-0000-0000-C000-000000000046}"}],
        )
    )
    out.append(
        case(
            "references.the-hosts-own-library-is-implicit",
            "Excel's library is part of every Excel project without a reference, which is "
            "why the References dialog shows it ticked and greyed. Adding it twice is refused.",
            "workbook",
            [
                step(
                    "xlide_manage_reference",
                    {"file_path": "${fixture}", "action": "add", "library": "Excel"},
                    error_contains="without a reference",
                )
            ],
        )
    )
    out.append(
        case(
            "analysis.a-library-the-project-does-not-reference-is-an-error",
            "Word.Document in a workbook with no reference to Word does not compile. The "
            "analyzer is given the project's references, so it says so.",
            "workbook",
            [
                step(
                    "xlide_write_module",
                    {"file_path": "${fixture}", "module_name": "Reports", "source": WORD_CODE},
                ),
                step("xlide_analyze", {"file_path": "${fixture}"}),
            ],
            [{"path": "problems", "contains": "missing-library-reference"}],
        )
    )
    out.append(
        case(
            "forms.a-new-form-references-microsoft-forms",
            "The VBA editor references Microsoft Forms when it inserts a UserForm, and the "
            "names a form's own event procedures use are its types: without it they do not "
            "compile, as the editor's compiler confirmed.",
            "workbook",
            [
                step(
                    "xlide_manage_form",
                    {"file_path": "${fixture}", "action": "create", "form_name": "Wizard"},
                ),
                step("xlide_list_references", {"file_path": "${fixture}"}),
            ],
            [{"path": "references", "contains": "{0D452EE1-E08F-101A-852E-02608C4D0BB4}"}],
        )
    )

    # ---------------------------------------------------------- adding shapes
    out.append(
        case(
            "shapes.a-button-is-added-with-the-macro-it-runs",
            "The usual reason to add a shape: a button that runs the Sub just written, so "
            "the user has a way to start it.",
            "shapes_workbook",
            [
                step(
                    "xlide_manage_shape",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Controls",
                        "action": "add",
                        "shape_name": "Refresh",
                        "kind": "button",
                        "cell": "E8",
                        "text": "Refresh",
                        "macro": "Module1.DoTheThing",
                    },
                ),
                step("xlide_list_shapes", {"file_path": "${fixture}"}),
            ],
            [
                {"path": "shape_count", "equals": 4},
                {"path": "macros_run_by_shapes", "contains": "Refresh"},
                {"path": "sheets[0].shapes", "contains": '"cells": "E8'},
            ],
        )
    )
    out.append(
        case(
            "shapes.a-removed-control-is-gone-whole",
            "A Forms control is four parts. Removing one and leaving the rest is a "
            "relationship to nothing, which Excel meets by repairing the workbook.",
            "shapes_workbook",
            [
                step(
                    "xlide_manage_shape",
                    {
                        "file_path": "${fixture}",
                        "sheet": "Controls",
                        "action": "remove",
                        "shape_name": "RunButton",
                    },
                ),
                step("xlide_list_shapes", {"file_path": "${fixture}"}),
            ],
            [
                {"path": "shape_count", "equals": 2},
                {"path": "sheets[0].shapes", "not_contains": "RunButton"},
            ],
        )
    )
    out.append(
        case(
            "shapes.a-check-box-reports-its-state",
            "A check box's value is spelled three ways in the file and none is a plain val; "
            "an unticked box has to read as unticked.",
            "shapes_workbook",
            [step("xlide_list_shapes", {"file_path": "${fixture}"})],
            [{"path": "sheets[0].shapes", "contains": '"checked": false'}],
        )
    )

    # ------------------------------------------------------------ calculation
    out.append(
        case(
            "cells.calculate-works-a-written-formula-out",
            "A formula written to the file has no result there until Excel opens it. "
            "calculate works it out in memory, and says what did.",
            "plain_workbook",
            [
                step(
                    "xlide_write_cells",
                    {**sheet, "start_cell": "A1", "data": [[2], [3], ["=SUM(A1:A2)"]]},
                ),
                step("xlide_read_cells", {**sheet, "cell_range": "A3", "calculate": True}),
            ],
            [
                {"path": "values", "equals": [[5]]},
                {"path": "recalculated", "equals": True},
                {"path": "calculated_by", "contains": "formula engine"},
            ],
        )
    )
    out.append(
        case(
            "cells.what-the-engine-cannot-work-out-is-named",
            "A cell whose function the engine lacks keeps Excel's cached value. Passing that "
            "off as fresh is what the answer is shaped to prevent.",
            "plain_workbook",
            [
                step(
                    "xlide_write_cells",
                    {**sheet, "start_cell": "A1", "data": [['=WEBSERVICE("http://example.com")']]},
                ),
                step("xlide_read_cells", {**sheet, "cell_range": "A1", "calculate": True}),
            ],
            [
                {"path": "recalculated", "equals": False},
                {"path": "kept_cached.A1", "contains": "WEBSERVICE"},
            ],
        )
    )
    out.append(
        case(
            "cells.a-formula-can-be-tried-before-it-is-written",
            "Checking a formula costs a call and changes nothing.",
            "plain_workbook",
            [
                step("xlide_write_cells", {**sheet, "start_cell": "A1", "data": [[2], [3]]}),
                step("xlide_evaluate_formula", {**sheet, "formula": "=SUM(A1:A2)*10"}),
            ],
            [{"path": "value", "equals": 50}],
        )
    )
    out.append(
        case(
            "cells.text-in-several-fonts-round-trips",
            "A cell can hold text in more than one font, and what a write sends as runs "
            "reads back as the same runs.",
            "plain_workbook",
            [
                step(
                    "xlide_write_cells",
                    {
                        **sheet,
                        "start_cell": "A1",
                        "data": [
                            [{"rich_text": [{"text": "Total ", "bold": True}, {"text": "42"}]}]
                        ],
                    },
                ),
                step("xlide_read_cells", {**sheet, "cell_range": "A1", "include": "rich_text"}),
            ],
            [
                {"path": "rich_text", "contains": '"bold": true'},
                {"path": "rich_text", "contains": "Total "},
            ],
        )
    )

    # ---------------------------------------------------------------- filters
    out.append(
        case(
            "filters.set-hides-the-rows-it-filters-out",
            "Excel does not apply a filter when it opens a workbook; it shows the rows as the "
            "file marks them. Criteria written without the rows hidden open with every row "
            "showing.",
            "plain_workbook",
            [
                step("xlide_write_cells", {**sheet, "start_cell": "A1", "data": SALES}),
                step(
                    "xlide_manage_filter",
                    {
                        **sheet,
                        "action": "set",
                        "cell_range": "A1:B6",
                        "column": "Region",
                        "criteria1": "=West",
                    },
                ),
            ],
            [
                {"path": "rows.hidden", "equals": 3},
                {"path": "rows.shown", "equals": 2},
            ],
        )
    )

    # --------------------------------------------------------------- comments
    out.append(
        case(
            "comments.a-note-is-written-and-read",
            "A note is how the next reader of a workbook learns why a cell is what it is.",
            "plain_workbook",
            [
                step(
                    "xlide_manage_comment",
                    {**sheet, "action": "set", "cell": "B2", "text": "Checked", "author": "A"},
                ),
                step("xlide_manage_comment", {**sheet}),
            ],
            [
                {"path": "count", "equals": 1},
                {"path": "comments", "contains": '"kind": "note"'},
                {"path": "comments", "contains": "Checked"},
            ],
        )
    )

    # ----------------------------------------------------------------- charts
    out.append(
        case(
            "charts.a-chart-is-added-with-its-series",
            "A chart is read back the way Excel's formula bar shows a series, so an agent "
            "can check it charts what it was meant to.",
            "plain_workbook",
            [
                step(
                    "xlide_write_cells",
                    {**sheet, "start_cell": "A1", "data": [["Month", "Sales"], ["Jan", 10],
                                                           ["Feb", 14]]},
                ),
                step(
                    "xlide_add_chart",
                    {
                        **sheet,
                        "data_range": "A1:B3",
                        "chart_type": "column",
                        "cell": "D2",
                        "chart_name": "Trend",
                    },
                ),
            ],
            [
                {"path": "chart.name", "equals": "Trend"},
                {"path": "chart.series", "contains": "=SERIES("},
            ],
        )
    )
    return out


def build() -> dict[str, Any]:
    from xlide_mcp import __version__

    return {
        "conformance_version": __version__,
        "reference_implementation": "python",
        "note": (
            "Behaviour every implementation in this repository owes. The Python suite runs "
            "this file, so a case that is wrong fails there before a port ever sees it."
        ),
        "requires": {
            "files": "Reads and writes the Office file. No Office installation, any platform.",
            "office": "Runs VBA in a desktop application. Windows, with the application.",
            "git": "Reads and writes the Office file, and needs git on the PATH.",
            "live": "Talks to a running xlide_vbide session inside the Visual Basic Editor.",
        },
        "fixtures": FIXTURES,
        "case_count": len(cases()),
        "cases": cases(),
    }


def render(corpus: dict[str, Any]) -> str:
    return json.dumps(corpus, indent=2) + "\n"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Export the conformance corpus.")
    parser.add_argument("--check", action="store_true", help="Fail if the file is out of date.")
    parser.add_argument("--out", type=Path, default=CONFORMANCE_PATH)
    args = parser.parse_args(argv)

    rendered = render(build())
    if args.check:
        if not args.out.is_file() or args.out.read_text(encoding="utf-8") != rendered:
            print(
                f"{args.out} is out of date. Regenerate: python tools/export_conformance.py",
                file=sys.stderr,
            )
            return 1
        print(f"{args.out.name} is current.")
        return 0

    args.out.parent.mkdir(parents=True, exist_ok=True)
    # Written LF on every platform. The repository normalizes to LF, so an
    # artifact regenerated on Windows with native line endings would read as
    # modified the moment it was written.
    args.out.write_text(rendered, encoding="utf-8", newline="\n")
    print(f"Wrote {args.out} ({len(cases())} cases).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
