from __future__ import annotations

import json
import time
from io import BytesIO
from types import SimpleNamespace

import pytest
from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook
from docx import Document as WordDocument
from PIL import Image

from backend import agent, main


class FakeMessage:
    def __init__(self, content=None, tool_calls=None):
        self.content = content
        self.tool_calls = tool_calls

    def model_dump(self, exclude_none=True):
        result = {"role": "assistant"}
        if self.content is not None:
            result["content"] = self.content
        if self.tool_calls is not None:
            result["tool_calls"] = self.tool_calls
        return result


class FakeGroq:
    def __init__(self, messages):
        self.messages = list(messages)
        self.chat = SimpleNamespace(completions=self)

    def create(self, **kwargs):
        message = self.messages.pop(0)
        if isinstance(message, Exception):
            raise message
        return SimpleNamespace(choices=[SimpleNamespace(message=message)])


def xlsx_bytes() -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet.append(["Name", "Age"])
    sheet.append(["Asha", 30])
    sheet.append(["Ben", 25])
    workbook.create_sheet("Notes").append(["Private note"])
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def docx_bytes() -> bytes:
    document = WordDocument()
    document.add_heading("Project update", level=1)
    document.add_paragraph("Draft status")
    table = document.add_table(rows=2, cols=2, style="Table Grid")
    table.cell(0, 0).text, table.cell(0, 1).text = "Task", "Owner"
    table.cell(1, 0).text, table.cell(1, 1).text = "Review", "Asha"
    output = BytesIO()
    document.save(output)
    return output.getvalue()


@pytest.fixture
def client():
    with TestClient(main.app) as test_client:
        yield test_client


def upload_workbook(client: TestClient) -> tuple[str, str, bytes]:
    session_id = client.post("/api/sessions").json()["session_id"]
    original = xlsx_bytes()
    response = client.post(f"/api/sessions/{session_id}/files",
                           files=[("files", ("staff.xlsx", original,
                                              "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))])
    return session_id, response.json()["files"][0]["file_id"], original


def wait_for_command(client: TestClient, session_id: str, response):
    assert response.status_code in {200, 202}, response.text
    result = response.json()
    if result.get("status") != "running":
        return result
    for _ in range(200):
        result = client.get(
            f"/api/sessions/{session_id}/commands/{result['command_id']}"
        ).json()
        if result.get("status") != "running":
            return result
        time.sleep(0.01)
    raise AssertionError("Agent command did not finish")


def tool_call(call_id: str, name: str, args: dict) -> FakeMessage:
    return FakeMessage(tool_calls=[{"id": call_id, "type": "function", "function": {
        "name": name, "arguments": json.dumps(args)}}])


def use_fake_groq(monkeypatch, *messages):
    fake = FakeGroq(messages)
    monkeypatch.setattr(agent, "_model_client", lambda: (fake.chat.completions.create, "test-model"))


def test_failed_publish_removes_generated_outputs(client, monkeypatch):
    session_id, file_id, _ = upload_workbook(client)
    session = main.sessions[session_id]
    context = agent.start_command(session, "Generate workbooks", output_format="xlsx")
    for name in ("first", "second"):
        path = context.work_dir / f"{name}.xlsx"
        path.write_bytes(xlsx_bytes())
        context.working_paths[name] = path
        context.generated_ids.append(name)

    original_files = session.files.copy()
    original_paths = set(session.directory.iterdir())
    copy = agent.shutil.copy2

    def fail_second_copy(source, destination):
        if source == context.working_paths["second"]:
            destination.write_bytes(b"partial")
            raise OSError("second copy failed")
        return copy(source, destination)

    monkeypatch.setattr(agent.shutil, "copy2", fail_second_copy)
    with pytest.raises(OSError, match="second copy failed"):
        agent._commit_result(session, context, "Generated workbooks")

    assert session.files == original_files
    assert session.current_file_ids == [file_id]
    assert session.undo_history == []
    assert session.chat_history == []
    assert set(session.directory.iterdir()) == original_paths


def test_clear_range_language_uses_the_correct_axis():
    name, args = agent._normalize_tool_request(
        "delete_rows", {"file_id": "file", "sheet": "Data", "rows": "5:8"},
        "delete all values in rows 5-8",
    )
    assert (name, args["rows"]) == ("clear_rows", "5:8")
    name, args = agent._normalize_tool_request(
        "delete_row", {"file_id": "file", "sheet": "Data", "index": "I-J"},
        "clear rows from I-J",
    )
    assert (name, args["columns"]) == ("clear_columns", "I:J")
    name, args = agent._normalize_tool_request(
        "delete_columns", {"file_id": "file", "sheet": "Data", "columns": "I:J"},
        "clear rows I-J",
    )
    assert (name, args["columns"]) == ("clear_columns", "I:J")
    name, args = agent._normalize_tool_request(
        "delete_rows", {"file_id": "file", "sheet": "Data", "rows": "I-K"},
        "delete rows I-K because they contain unwanted noisy data",
    )
    assert (name, args["columns"]) == ("delete_columns", "I:K")


def test_explicit_delete_row_and_column_commands_select_the_right_tools():
    """Groq may suggest a nearby tool; the server must preserve coordinate intent."""
    name, args = agent._normalize_tool_request(
        "delete_columns", {"file_id": "file", "sheet": "Data", "columns": "5-7"},
        "delete rows 5-7 (it is unwanted data)",
    )
    assert (name, args["rows"]) == ("delete_rows", "5:7")

    name, args = agent._normalize_tool_request(
        "delete_rows", {"file_id": "file", "sheet": "Data", "rows": "I-L"},
        "delete column I-L",
    )
    assert (name, args["columns"]) == ("delete_columns", "I:L")


def test_tool_command_creates_downloadable_copy_and_undoes(client, monkeypatch):
    session_id, file_id, original = upload_workbook(client)
    use_fake_groq(monkeypatch,
                  tool_call("call-1", "update_cells", {"file_id": file_id, "sheet": "Employees",
                                                          "updates": {"A2": "Anya"}}),
                  FakeMessage(content="Updated the first employee name."))
    response = client.post(f"/api/sessions/{session_id}/commands",
                           json={"command": "Change the first employee name to Anya"})
    preview = wait_for_command(client, session_id, response)
    assert preview["confirmation"]["title"] == "Review overwrite"
    result = wait_for_command(client, session_id, client.post(f"/api/sessions/{session_id}/commands/confirm",
                              json={"confirmation_id": preview["confirmation_id"], "confirmed": True}))
    assert result["status"] == "complete" and result["can_undo"] is True
    assert len(result["usage"]["requests"]) == 2
    assert all(request["elapsed_seconds"] >= 0 for request in result["usage"]["requests"])
    assert result["files"][0]["file_name"] == "edited-cells.xlsx"
    current_files = client.get(f"/api/sessions/{session_id}/files").json()["files"]
    edited_listing = next(item for item in current_files if item["is_current"])
    assert edited_listing["is_output"] is True
    assert client.get(
        f"/api/sessions/{session_id}/files/{edited_listing['file_id']}/download"
    ).status_code == 200
    output = client.get(f"/api/sessions/{session_id}/files/{result['files'][0]['file_id']}/download")
    changed = load_workbook(BytesIO(output.content), data_only=True)
    assert changed["Employees"]["A2"].value == "Anya"
    changed.close()
    source = client.get(f"/api/sessions/{session_id}/files/{file_id}/download")
    assert source.content == original

    undone = client.post(f"/api/sessions/{session_id}/undo")
    assert undone.status_code == 200 and undone.json()["can_undo"] is False
    assert undone.json()["current_files"][0]["file_name"] == "staff.xlsx"
    assert client.get(f"/api/sessions/{session_id}/files/{result['files'][0]['file_id']}/download").status_code == 404


def test_destructive_call_requires_confirmation_and_can_be_cancelled(client, monkeypatch):
    session_id, file_id, original = upload_workbook(client)
    use_fake_groq(monkeypatch, tool_call("call-del", "delete_sheet",
                                         {"file_id": file_id, "sheet": "Notes"}), FakeMessage(content="Done."))
    response = client.post(f"/api/sessions/{session_id}/commands", json={"command": "Delete Notes sheet"})
    pending = wait_for_command(client, session_id, response)
    assert pending["status"] == "confirmation_required"
    assert "Notes" in pending["confirmation"]["detail"]
    assert pending["confirmation"]["exact"]["values"] == [["Private note"]]
    assert client.get(f"/api/sessions/{session_id}/files/{file_id}/download").content == original
    cancelled = client.post(f"/api/sessions/{session_id}/commands/confirm",
                            json={"confirmation_id": pending["confirmation_id"], "confirmed": False})
    assert cancelled.status_code == 200 and cancelled.json()["status"] == "cancelled"
    assert client.get(f"/api/sessions/{session_id}/files/{file_id}/download").content == original


def test_confirmed_destructive_call_creates_copy_and_undo_restores(client, monkeypatch):
    session_id, file_id, original = upload_workbook(client)
    use_fake_groq(monkeypatch,
                  tool_call("call-del", "delete_sheet", {"file_id": file_id, "sheet": "Notes"}),
                  FakeMessage(content="Deleted the Notes sheet."))
    pending_response = client.post(f"/api/sessions/{session_id}/commands", json={"command": "Delete Notes sheet"})
    pending = wait_for_command(client, session_id, pending_response)
    confirmed_response = client.post(f"/api/sessions/{session_id}/commands/confirm",
                                     json={"confirmation_id": pending["confirmation_id"], "confirmed": True})
    result = wait_for_command(client, session_id, confirmed_response)
    assert result["status"] == "complete"
    edited = client.get(f"/api/sessions/{session_id}/files/{result['files'][0]['file_id']}/download")
    workbook = load_workbook(BytesIO(edited.content))
    assert workbook.sheetnames == ["Employees"]
    workbook.close()
    assert client.get(f"/api/sessions/{session_id}/files/{file_id}/download").content == original
    assert client.post(f"/api/sessions/{session_id}/undo").status_code == 200


@pytest.mark.parametrize("command,name,args", [
    ("Generate a docx about AI and ML in at most five pages", "create_document",
     {"title": "AI and ML", "pages": [{"heading": "Artificial intelligence", "text": "Machine learning uses data."}]}),
    ("Create an Excel budget", "create_workbook",
     {"title": "Budget", "sheets": [{"name": "Expenses", "rows": [["Item", "Cost"], ["Rent", 500]]}]}),
])
def test_generate_without_upload(client, monkeypatch, command, name, args):
    sid = client.post("/api/sessions").json()["session_id"]
    use_fake_groq(monkeypatch, tool_call("create", name, args))
    result = wait_for_command(client, sid, client.post(f"/api/sessions/{sid}/commands", json={"command": command}))
    assert result["status"] == "complete"
    output, = result["files"]
    assert result["current_files"][0]["file_id"] == output["file_id"]
    data = BytesIO(client.get(output["download_url"]).content)
    if name == "create_document":
        assert WordDocument(data).paragraphs[1].text == "Machine learning uses data."
    else:
        assert load_workbook(data)["Expenses"]["B2"].value == 500
    assert client.post(f"/api/sessions/{sid}/undo").json()["current_files"] == []
    assert client.get(output["download_url"]).status_code == 404


def test_format_picker_creates_word_file_with_existing_workbook(client, monkeypatch):
    sid, original_id, original = upload_workbook(client)
    use_fake_groq(monkeypatch, tool_call("draft", "create_document", {
        "title": "AI brief", "pages": [{"heading": "AI", "text": "Models learn from examples."}],
    }))
    started = client.post(f"/api/sessions/{sid}/commands", json={"command": "AI brief", "output_format": "docx"})
    result = wait_for_command(client, sid, started)
    assert result["files"][0]["file_name"] == "AI brief.docx"
    assert client.get(f"/api/sessions/{sid}/files/{original_id}/download").content == original


def test_draft_from_template_then_revise(client, monkeypatch):
    template = WordDocument()
    template.sections[0].header.paragraphs[0].text = "Research briefs"
    paragraph = template.add_heading("", level=1)
    paragraph.add_run("{{to").bold = True
    paragraph.add_run("pic}}")
    template.add_table(rows=1, cols=1).cell(0, 0).text = "{{finding}}"
    buffer = BytesIO()
    template.save(buffer)
    sid = client.post("/api/sessions").json()["session_id"]
    source = client.post(f"/api/sessions/{sid}/files", files=[
        ("files", ("brief.docx", buffer.getvalue(), "application/octet-stream"))
    ]).json()["files"][0]["file_id"]
    use_fake_groq(monkeypatch, tool_call("draft", "draft_from_template", {
        "file_id": source, "title": "AI brief",
        "replacements": [{"source": "{{topic}}", "text": "AI & ML"},
                         {"source": "{{finding}}", "text": "Models learn from data."}],
        "append": [{"style": "Normal", "text": "Review the results."}],
    }))
    result = wait_for_command(client, sid, client.post(f"/api/sessions/{sid}/commands",
                              json={"command": "Use brief.docx as a template for an AI brief"}))
    draft, = result["files"]
    loaded = WordDocument(BytesIO(client.get(draft["download_url"]).content))
    assert loaded.paragraphs[0].text == "AI & ML" and loaded.paragraphs[0].runs[0].bold
    assert loaded.tables[0].cell(0, 0).text == "Models learn from data."
    assert loaded.sections[0].header.paragraphs[0].text == "Research briefs"
    assert client.get(f"/api/sessions/{sid}/files/{source}/download").content == buffer.getvalue()
    use_fake_groq(monkeypatch, tool_call("edit", "word_edit_paragraph", {
        "file_id": draft["file_id"], "index": 1, "text": "Check accuracy."
    }), FakeMessage(content="Revised the brief."))
    revised = wait_for_command(client, sid, client.post(f"/api/sessions/{sid}/commands",
                               json={"command": "Revise the closing line of the AI brief"}))
    assert revised["confirmation"]["title"] == "Review overwrite"
    revised = wait_for_command(client, sid, client.post(f"/api/sessions/{sid}/commands/confirm",
                              json={"confirmation_id": revised["confirmation_id"], "confirmed": True}))
    loaded = WordDocument(BytesIO(client.get(revised["files"][0]["download_url"]).content))
    assert loaded.paragraphs[1].text == "Check accuracy."


def test_generation_checks_page_limit_before_writing(tmp_path):
    path = tmp_path / "draft.docx"
    pages = [{"heading": "Topic", "text": "Content"}] * 6
    with pytest.raises(ValueError, match="at most 5 pages"):
        agent.generation.write_document(path, {"title": "AI", "pages": pages}, "No more than five pages")
    assert not path.exists()


def test_merge_command_uses_output_as_current_and_undo_restores_sources(client, monkeypatch):
    session_id = client.post("/api/sessions").json()["session_id"]
    response = client.post(f"/api/sessions/{session_id}/files", files=[
        ("files", ("one.csv", "Name,Age\nAsha,30\n".encode(), "text/csv")),
        ("files", ("two.csv", "Name,Age\nBen,25\n".encode(), "text/csv")),
    ])
    ids = [item["file_id"] for item in response.json()["files"]]
    use_fake_groq(monkeypatch,
                  tool_call("merge-1", "merge_files", {"file_ids": ids, "mode": "append"}),
                  FakeMessage(content="Merged the two files."))
    merged = client.post(f"/api/sessions/{session_id}/commands", json={"command": "Merge all files"})
    result = wait_for_command(client, session_id, merged)
    assert len(result["current_files"]) == 1
    assert result["current_files"][0]["file_name"] == "merged.xlsx"
    output_id = result["files"][0]["file_id"]
    workbook = load_workbook(BytesIO(client.get(
        f"/api/sessions/{session_id}/files/{output_id}/download").content), data_only=True)
    assert workbook["Merged"]["A2"].value == "Asha"
    assert workbook["Merged"]["A3"].value == "Ben"
    workbook.close()
    undone = client.post(f"/api/sessions/{session_id}/undo")
    assert [item["file_name"] for item in undone.json()["current_files"]] == ["one.csv", "two.csv"]


def test_all_column_dedupe_uses_actual_sheet_end_even_if_model_range_is_short(client, monkeypatch):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "List - 2"
    sheet.append(["SI. No.", "Superset ID", "Name", "Degree", "Department"])
    source_rows = []
    for number in range(1, 24):
        row = [number, 8000000 + number, f"Student {number}", "B.Tech.", "CSE"]
        sheet.append(row)
        source_rows.append(row)
    duplicate_rows = [source_rows[index - 1] for index in (14, 17, 18, 19)]
    for row in duplicate_rows:
        sheet.append(row)
    buffer = BytesIO()
    workbook.save(buffer)
    original = buffer.getvalue()

    session_id = client.post("/api/sessions").json()["session_id"]
    upload = client.post(f"/api/sessions/{session_id}/files", files=[
        ("files", ("students.xlsx", original,
                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
    ])
    file_id = upload.json()["files"][0]["file_id"]
    use_fake_groq(monkeypatch,
                  tool_call("dedupe", "remove_duplicates", {
                      "file_id": file_id, "sheet": "List - 2",
                      "cell_range": "A1:E27", "columns": None,
                  }),
                  FakeMessage(content="Removed four duplicate rows across the full sheet."))
    initial = client.post(f"/api/sessions/{session_id}/commands",
                          json={"command": "delete duplicate from every column"})
    pending = wait_for_command(client, session_id, initial)
    assert pending["status"] == "confirmation_required"
    preview = pending["confirmation"]["exact"]["duplicate_rows"]
    assert len(preview) == 4
    assert preview[-1]["row_number"] == 28
    assert preview[-1]["values"][0] == 19

    confirmed = client.post(f"/api/sessions/{session_id}/commands/confirm", json={
        "confirmation_id": pending["confirmation_id"], "confirmed": True,
    })
    result = wait_for_command(client, session_id, confirmed)
    output_id = result["files"][0]["file_id"]
    output = client.get(f"/api/sessions/{session_id}/files/{output_id}/download")
    edited = load_workbook(BytesIO(output.content), data_only=True)
    edited_sheet = edited["List - 2"]
    assert edited_sheet.max_row == 24
    assert sum(1 for row in edited_sheet.iter_rows(min_row=2, values_only=True)
               if row[0] == 19) == 1
    edited.close()
    assert client.get(f"/api/sessions/{session_id}/files/{file_id}/download").content == original


def test_sort_then_duplicate_confirmation_reports_progress_and_exact_rows(client, monkeypatch):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Students"
    sheet.append(["Superset ID", "Name"])
    sheet.append([300, "C"])
    sheet.append([100, "A"])
    sheet.append([100, "A"])
    buffer = BytesIO()
    workbook.save(buffer)
    session_id = client.post("/api/sessions").json()["session_id"]
    uploaded = client.post(f"/api/sessions/{session_id}/files", files=[
        ("files", ("students.xlsx", buffer.getvalue(),
                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
    ]).json()["files"][0]
    use_fake_groq(monkeypatch,
                  tool_call("sort", "sort", {"file_id": uploaded["file_id"], "sheet": "Students",
                                                "cell_range": "A1:B4", "column": "A", "order": "asc"}),
                  tool_call("dedupe", "remove_duplicates", {"file_id": uploaded["file_id"],
                                                               "sheet": "Students", "cell_range": None,
                                                               "columns": None}), FakeMessage(content="Done."))
    started = client.post(f"/api/sessions/{session_id}/commands",
                          json={"command": "Sort by Superset ID then remove duplicate rows across all columns"})
    pending = wait_for_command(client, session_id, started)
    assert pending["status"] == "confirmation_required"
    tools = [event["tool"] for event in pending["activity"]]
    assert "sort" in tools
    assert "remove_duplicates" in tools
    assert pending["confirmation"]["steps"][-1]["exact"]["duplicate_rows"] == [
        {"row_number": 3, "values": [100, "A"]}
    ]


def test_delete_rows_g_to_j_maps_to_confirmed_column_range(client, monkeypatch):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Data"
    sheet.append(["A", "B", "C", "D", "E", "F", "G value", "H value", "I value", "J value", "K value"])
    sheet.append(list(range(11)))
    buffer = BytesIO()
    workbook.save(buffer)
    session_id = client.post("/api/sessions").json()["session_id"]
    uploaded = client.post(f"/api/sessions/{session_id}/files", files=[
        ("files", ("wide.xlsx", buffer.getvalue(),
                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
    ]).json()["files"][0]

    # Simulate a model mistake: it routes the G:J request to the single-row tool.
    use_fake_groq(monkeypatch,
                  tool_call("wrong-axis", "delete_row", {"file_id": uploaded["file_id"],
                                                            "sheet": "Data", "index": "G-J"}),
                  FakeMessage(content="Removed columns G through J."))
    started = client.post(f"/api/sessions/{session_id}/commands",
                          json={"command": "delete rows G-J because they contain unwanted noisy data"})
    pending = wait_for_command(client, session_id, started)
    assert pending["status"] == "confirmation_required"
    assert pending["confirmation"]["target"]["columns"] == "G:J"
    assert pending["confirmation"]["exact"]["columns"] == [
        "G: G value", "H: H value", "I: I value", "J: J value"
    ]
    assert pending["confirmation"]["exact"]["scope"] == "entire columns"
    assert pending["confirmation"]["exact"]["data_rows"] == 1
    assert pending["confirmation"]["exact"]["sample_values_first_8_rows"] == [[6, 7, 8, 9]]

    confirmed = client.post(f"/api/sessions/{session_id}/commands/confirm", json={
        "confirmation_id": pending["confirmation_id"], "confirmed": True,
    })
    result = wait_for_command(client, session_id, confirmed)
    output_id = result["files"][0]["file_id"]
    output = client.get(f"/api/sessions/{session_id}/files/{output_id}/download")
    edited = load_workbook(BytesIO(output.content), data_only=True)
    assert [cell.value for cell in edited["Data"][1]] == ["A", "B", "C", "D", "E", "F", "K value"]
    assert [cell.value for cell in edited["Data"][2]] == [0, 1, 2, 3, 4, 5, 10]
    edited.close()


def test_clear_column_and_row_ranges_keep_structure(client, monkeypatch):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Data"
    for row in [["ID", "Name", "Score"], [1, "A", 10], [2, "B", 20], [3, "C", 30], [4, "D", 40]]:
        sheet.append(row)
    buffer = BytesIO()
    workbook.save(buffer)
    session_id = client.post("/api/sessions").json()["session_id"]
    uploaded = client.post(f"/api/sessions/{session_id}/files", files=[
        ("files", ("clear.xlsx", buffer.getvalue(),
                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
    ]).json()["files"][0]

    # Recover a model that chooses row deletion for an instruction to remove row values.
    use_fake_groq(monkeypatch,
                  tool_call("wrong-operation", "delete_rows", {"file_id": uploaded["file_id"],
                                                                   "sheet": "Data", "rows": "3:4"}),
                  FakeMessage(content="Cleared the requested values."))
    started = client.post(f"/api/sessions/{session_id}/commands",
                          json={"command": "delete all values in rows 3-4"})
    pending = wait_for_command(client, session_id, started)
    assert pending["status"] == "confirmation_required"
    assert pending["confirmation"]["title"] == "Clear row values"
    assert pending["confirmation"]["exact"]["scope"] == "row values (rows retained)"

    confirmed = client.post(f"/api/sessions/{session_id}/commands/confirm", json={
        "confirmation_id": pending["confirmation_id"], "confirmed": True,
    })
    result = wait_for_command(client, session_id, confirmed)
    output = client.get(f"/api/sessions/{session_id}/files/{result['files'][0]['file_id']}/download")
    edited = load_workbook(BytesIO(output.content), data_only=True)
    assert list(edited["Data"].values) == [
        ("ID", "Name", "Score"), (1, "A", 10), (None, None, None), (None, None, None), (4, "D", 40)
    ]
    edited.close()


def test_numeric_row_range_requires_exact_confirmation_and_preserves_header(client, monkeypatch):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Data"
    for row in [["ID", "Name"], [1, "A"], [2, "B"], [3, "C"], [4, "D"]]:
        sheet.append(row)
    buffer = BytesIO()
    workbook.save(buffer)
    session_id = client.post("/api/sessions").json()["session_id"]
    uploaded = client.post(f"/api/sessions/{session_id}/files", files=[
        ("files", ("rows.xlsx", buffer.getvalue(),
                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
    ]).json()["files"][0]

    # Recover a model choosing the single-row tool for a numeric span.
    use_fake_groq(monkeypatch,
                  tool_call("wrong-axis", "delete_row", {"file_id": uploaded["file_id"],
                                                            "sheet": "Data", "index": "3-4"}),
                  FakeMessage(content="Deleted rows 3 through 4."))
    started = client.post(f"/api/sessions/{session_id}/commands",
                          json={"command": "delete rows 3-4"})
    pending = wait_for_command(client, session_id, started)
    assert pending["status"] == "confirmation_required"
    assert pending["confirmation"]["target"]["rows"] == "3:4"
    assert pending["confirmation"]["exact"]["rows"] == "3:4"
    assert pending["confirmation"]["exact"]["sample_values_first_8_rows"] == [[2, "B"], [3, "C"]]

    confirmed = client.post(f"/api/sessions/{session_id}/commands/confirm", json={
        "confirmation_id": pending["confirmation_id"], "confirmed": True,
    })
    result = wait_for_command(client, session_id, confirmed)
    output_id = result["files"][0]["file_id"]
    output = client.get(f"/api/sessions/{session_id}/files/{output_id}/download")
    edited = load_workbook(BytesIO(output.content), data_only=True)
    assert list(edited["Data"].values) == [("ID", "Name"), (1, "A"), (4, "D")]
    edited.close()


def test_word_command_creates_an_edited_copy_and_requires_confirmation_for_deletion(client, monkeypatch):
    session_id = client.post("/api/sessions").json()["session_id"]
    uploaded = client.post(f"/api/sessions/{session_id}/files", files=[
        ("files", ("update.docx", docx_bytes(),
                   "application/vnd.openxmlformats-officedocument.wordprocessingml.document"))
    ]).json()["files"][0]
    inspected = client.post(f"/api/sessions/{session_id}/inspect")
    assert inspected.status_code == 200
    assert inspected.json()["files"][0]["summary"]["paragraph_count"] == 2

    use_fake_groq(monkeypatch,
                  tool_call("word-edit", "word_edit_paragraph", {"file_id": uploaded["file_id"],
                                                                    "index": 1, "text": "Approved status"}),
                  FakeMessage(content="Updated the status paragraph."))
    started = client.post(f"/api/sessions/{session_id}/commands", json={"command": "Change the status to approved"})
    preview = wait_for_command(client, session_id, started)
    assert preview["confirmation"]["title"] == "Review overwrite"
    result = wait_for_command(client, session_id, client.post(f"/api/sessions/{session_id}/commands/confirm",
                              json={"confirmation_id": preview["confirmation_id"], "confirmed": True}))
    assert result["status"] == "complete"
    output = client.get(f"/api/sessions/{session_id}/files/{result['files'][0]['file_id']}/download")
    edited = WordDocument(BytesIO(output.content))
    assert edited.paragraphs[1].text == "Approved status"

    use_fake_groq(monkeypatch,
                  tool_call("word-delete", "word_delete_table", {"file_id": result["files"][0]["file_id"],
                                                                      "table_index": 0}),
                  FakeMessage(content="Removed the table."))
    started = client.post(f"/api/sessions/{session_id}/commands", json={"command": "Delete the table"})
    pending = wait_for_command(client, session_id, started)
    assert pending["status"] == "confirmation_required"
    assert pending["confirmation"]["title"] == "Delete Word table"
    assert pending["confirmation"]["exact"]["sample_rows"] == [["Task", "Owner"], ["Review", "Asha"]]


def test_word_content_preview_cancel_confirm_and_undo(client, monkeypatch):
    session_id = client.post("/api/sessions").json()["session_id"]
    original = docx_bytes()
    uploaded = client.post(f"/api/sessions/{session_id}/files", files=[
        ("files", ("update.docx", original, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"))
    ]).json()["files"][0]
    command = {"file_id": uploaded["file_id"], "action": "replace", "index": 1, "text": "Approved"}
    use_fake_groq(monkeypatch, tool_call("replace", "word_content", command), FakeMessage(content="Updated the paragraph."))
    pending = wait_for_command(client, session_id,
                               client.post(f"/api/sessions/{session_id}/commands", json={"command": "Rewrite the status"}))
    assert pending["status"] == "confirmation_required"
    assert "Draft status" in str(pending["confirmation"]["exact"])
    assert "Approved" in str(pending["confirmation"]["exact"])
    cancelled = client.post(f"/api/sessions/{session_id}/commands/confirm", json={
        "confirmation_id": pending["confirmation_id"], "confirmed": False,
    })
    assert wait_for_command(client, session_id, cancelled)["status"] == "cancelled"
    assert main.sessions[session_id].current_file_ids == [uploaded["file_id"]]
    assert client.get(f"/api/sessions/{session_id}/files/{uploaded['file_id']}/download").content == original

    use_fake_groq(monkeypatch, tool_call("replace", "word_content", command), FakeMessage(content="Updated the paragraph."))
    pending = wait_for_command(client, session_id,
                               client.post(f"/api/sessions/{session_id}/commands", json={"command": "Rewrite the status"}))
    approved = client.post(f"/api/sessions/{session_id}/commands/confirm", json={
        "confirmation_id": pending["confirmation_id"], "confirmed": True,
    })
    result = wait_for_command(client, session_id, approved)
    output = client.get(f"/api/sessions/{session_id}/files/{result['files'][0]['file_id']}/download")
    assert WordDocument(BytesIO(output.content)).paragraphs[1].text == "Approved"
    assert client.post(f"/api/sessions/{session_id}/undo").json()["status"] == "undone"


def test_compound_word_content_and_list_changes_use_one_confirmation(client, monkeypatch):
    session_id = client.post("/api/sessions").json()["session_id"]
    uploaded = client.post(f"/api/sessions/{session_id}/files", files=[
        ("files", ("update.docx", docx_bytes(), "application/vnd.openxmlformats-officedocument.wordprocessingml.document"))
    ]).json()["files"][0]
    use_fake_groq(monkeypatch,
                  tool_call("rewrite", "word_content", {"file_id": uploaded["file_id"], "action": "replace", "index": 1, "text": "Approved status"}),
                  tool_call("list", "word_list", {"file_id": uploaded["file_id"], "action": "convert", "paragraph": 1, "kind": "bullet"}),
                  FakeMessage(content="Rewrote and formatted the status."))
    pending = wait_for_command(client, session_id,
                               client.post(f"/api/sessions/{session_id}/commands", json={"command": "Rewrite and bullet the status"}))
    assert pending["status"] == "confirmation_required"
    assert [step["action"] for step in pending["confirmation"]["steps"]] == ["word_content", "word_list"]
    result = wait_for_command(client, session_id, client.post(f"/api/sessions/{session_id}/commands/confirm", json={
        "confirmation_id": pending["confirmation_id"], "confirmed": True,
    }))
    output = client.get(f"/api/sessions/{session_id}/files/{result['files'][0]['file_id']}/download")
    check = WordDocument(BytesIO(output.content))
    assert check.paragraphs[1].text == "Approved status"
    assert check.paragraphs[1].style.name == "List Bullet"
    assert client.post(f"/api/sessions/{session_id}/undo").json()["status"] == "undone"


def test_uploaded_image_is_inserted_into_same_session_document(client, monkeypatch):
    image = BytesIO()
    Image.new("RGB", (3, 2), "green").save(image, format="PNG")
    session_id = client.post("/api/sessions").json()["session_id"]
    uploaded = client.post(f"/api/sessions/{session_id}/files", files=[
        ("files", ("report.docx", docx_bytes(), "application/vnd.openxmlformats-officedocument.wordprocessingml.document")),
        ("files", ("figure.png", image.getvalue(), "image/png")),
    ]).json()["files"]
    document_id, image_id = [item["file_id"] for item in uploaded]
    use_fake_groq(monkeypatch,
                  tool_call("image", "word_graphic", {"file_id": document_id, "action": "insert_image",
                                                         "image_file_id": image_id, "width_inches": 1}),
                  FakeMessage(content="Inserted the uploaded figure."))
    pending = wait_for_command(client, session_id,
                               client.post(f"/api/sessions/{session_id}/commands", json={"command": "Insert figure.png in the report"}))
    assert pending["status"] == "confirmation_required"
    result = wait_for_command(client, session_id, client.post(f"/api/sessions/{session_id}/commands/confirm", json={
        "confirmation_id": pending["confirmation_id"], "confirmed": True,
    }))
    output = client.get(f"/api/sessions/{session_id}/files/{result['files'][0]['file_id']}/download")
    assert len(WordDocument(BytesIO(output.content)).inline_shapes) == 1
    assert not WordDocument(BytesIO(client.get(f"/api/sessions/{session_id}/files/{document_id}/download").content)).inline_shapes


def test_mail_merge_command_previews_and_publishes_generated_letters(client, monkeypatch):
    workbook = Workbook(); sheet = workbook.active; sheet.title = "People"
    sheet.append(["Name"]); sheet.append(["Asha"]); sheet.append(["Ben"])
    data = BytesIO(); workbook.save(data)
    template = WordDocument(); template.add_paragraph("Dear {{Name}}.")
    template_bytes = BytesIO(); template.save(template_bytes)
    session_id = client.post("/api/sessions").json()["session_id"]
    files = client.post(f"/api/sessions/{session_id}/files", files=[
        ("files", ("template.docx", template_bytes.getvalue(), "application/vnd.openxmlformats-officedocument.wordprocessingml.document")),
        ("files", ("people.xlsx", data.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
    ]).json()["files"]
    template_id, data_id = [item["file_id"] for item in files]
    use_fake_groq(monkeypatch,
                  tool_call("merge", "word_mail_merge", {"file_id": template_id, "data_file_id": data_id}),
                  FakeMessage(content="Created two letters."))
    pending = wait_for_command(client, session_id,
                               client.post(f"/api/sessions/{session_id}/commands", json={"command": "Create letters for the people in the spreadsheet"}))
    assert pending["status"] == "confirmation_required"
    assert "Generated 2 letters" in str(pending["confirmation"]["exact"])
    result = wait_for_command(client, session_id, client.post(f"/api/sessions/{session_id}/commands/confirm", json={
        "confirmation_id": pending["confirmation_id"], "confirmed": True,
    }))
    merged = WordDocument(BytesIO(client.get(f"/api/sessions/{session_id}/files/{result['files'][0]['file_id']}/download").content))
    text = "\n".join(paragraph.text for paragraph in merged.paragraphs)
    assert "Asha" in text and "Ben" in text
    assert client.post(f"/api/sessions/{session_id}/undo").json()["status"] == "undone"


def test_tracked_word_revision_uses_review_cancel_and_undo(client, monkeypatch):
    session_id = client.post("/api/sessions").json()["session_id"]
    original = docx_bytes()
    uploaded = client.post(f"/api/sessions/{session_id}/files", files=[
        ("files", ("draft.docx", original, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"))
    ]).json()["files"][0]
    args = {"file_id": uploaded["file_id"], "action": "track_replace", "paragraph": 1,
            "original": "Draft", "replacement": "Approved", "category": "spelling"}
    use_fake_groq(monkeypatch, tool_call("revision", "word_revision", args), FakeMessage(content="Tracked the correction."))
    pending = wait_for_command(client, session_id,
                               client.post(f"/api/sessions/{session_id}/commands", json={"command": "Correct the spelling with track changes"}))
    assert pending["status"] == "confirmation_required"
    assert "Draft" in str(pending["confirmation"]["exact"]) and "Approved" in str(pending["confirmation"]["exact"])
    cancelled = client.post(f"/api/sessions/{session_id}/commands/confirm", json={
        "confirmation_id": pending["confirmation_id"], "confirmed": False,
    })
    assert wait_for_command(client, session_id, cancelled)["status"] == "cancelled"
    assert client.get(f"/api/sessions/{session_id}/files/{uploaded['file_id']}/download").content == original

    use_fake_groq(monkeypatch, tool_call("revision", "word_revision", args), FakeMessage(content="Tracked the correction."))
    pending = wait_for_command(client, session_id,
                               client.post(f"/api/sessions/{session_id}/commands", json={"command": "Correct the spelling with track changes"}))
    result = wait_for_command(client, session_id, client.post(f"/api/sessions/{session_id}/commands/confirm", json={
        "confirmation_id": pending["confirmation_id"], "confirmed": True,
    }))
    output = client.get(f"/api/sessions/{session_id}/files/{result['files'][0]['file_id']}/download")
    assert WordDocument(BytesIO(output.content)).paragraphs[1]._p.xpath(".//w:ins")
    assert client.post(f"/api/sessions/{session_id}/undo").json()["status"] == "undone"


def test_malformed_groq_null_updates_recover_as_confirmed_cell_clear(client, monkeypatch):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "List - 2"
    sheet["G11"] = "remove me"
    sheet["G12"] = "also remove"
    sheet["H6"] = 42
    buffer = BytesIO()
    workbook.save(buffer)
    session_id = client.post("/api/sessions").json()["session_id"]
    uploaded = client.post(f"/api/sessions/{session_id}/files", files=[
        ("files", ("messy.xlsx", buffer.getvalue(),
                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
    ]).json()["files"][0]
    malformed = RuntimeError(
        "Error code: 400 - {'error': {'code': 'tool_use_failed', "
        "'message': 'Failed to parse tool call arguments as JSON', "
        "'failed_generation': '{\"name\": \"update_cells\", \"arguments\": "
        "{\"file_id\":\"" + uploaded["file_id"] + "\",\"sheet\":\"List - 2\", "
        "\"updates\":{\"G11\":null,\"G12\":null,\"H6\":null}}\"}'}}"
    )
    use_fake_groq(monkeypatch, malformed, FakeMessage(content="Cleared the selected values."))
    started = client.post(f"/api/sessions/{session_id}/commands",
                          json={"command": "delete all the unwanted data values you mentioned"})
    pending = wait_for_command(client, session_id, started)
    assert pending["status"] == "confirmation_required"
    confirmation = pending["confirmation"]
    assert confirmation["title"] == "Clear cell values"
    assert confirmation["exact"]["cells"] == [
        {"cell": "G11", "value": "remove me"},
        {"cell": "G12", "value": "also remove"},
        {"cell": "H6", "value": 42},
    ]

    confirmed = client.post(f"/api/sessions/{session_id}/commands/confirm", json={
        "confirmation_id": pending["confirmation_id"], "confirmed": True,
    })
    result = wait_for_command(client, session_id, confirmed)
    assert result["status"] == "complete"
    output = client.get(f"/api/sessions/{session_id}/files/{result['files'][0]['file_id']}/download")
    edited = load_workbook(BytesIO(output.content), data_only=True)
    assert edited["List - 2"]["G11"].value is None
    assert edited["List - 2"]["G12"].value is None
    assert edited["List - 2"]["H6"].value is None
    edited.close()

@pytest.mark.parametrize("approved", [True, False])
def test_compound_confirmation_is_single_use(client, monkeypatch, approved):
    session_id, file_id, original = upload_workbook(client)
    use_fake_groq(monkeypatch,
                  tool_call("first", "delete_sheet", {"file_id": file_id, "sheet": "Notes"}),
                  tool_call("second", "clear_rows", {"file_id": file_id, "sheet": "Employees", "rows": "2"}),
                  FakeMessage(content="Completed both edits."))
    url = f"/api/sessions/{session_id}/commands"
    first = wait_for_command(client, session_id, client.post(url, json={"command": "Delete Notes then clear row 2"}))
    assert [step["action"] for step in first["confirmation"]["steps"]] == ["delete_sheet", "clear_rows"]
    assert client.get(f"/api/sessions/{session_id}/files/{file_id}/download").content == original
    decision = {"confirmation_id": first["confirmation_id"], "confirmed": approved}
    result = wait_for_command(client, session_id, client.post(url + "/confirm", json=decision))
    assert client.post(url + "/confirm", json=decision).status_code == 404
    assert result["status"] == ("complete" if approved else "cancelled")
    if approved:
        book = load_workbook(BytesIO(client.get(result["files"][0]["download_url"]).content))
        assert book.sheetnames == ["Employees"] and book.active["A2"].value is None
        assert client.post(f"/api/sessions/{session_id}/undo").json()["status"] == "undone"
    assert client.get(f"/api/sessions/{session_id}/files/{file_id}/download").content == original


@pytest.mark.parametrize("approve", [True, False])
def test_clear_whole_docx_has_one_confirmation(client, approve):
    session = client.post("/api/sessions").json()["session_id"]
    url = f"/api/sessions/{session}"
    original = docx_bytes()
    file_id = client.post(url + "/files", files=[("files", ("demo.docx", original))]).json()["files"][0]["file_id"]
    pending = wait_for_command(client, session, client.post(url + "/commands", json={
        "command": "delete all the content from the file"}))
    assert pending["confirmation"]["action"] == "word_clear_document"
    decision = {"confirmation_id": pending["confirmation_id"], "confirmed": approve}
    result = wait_for_command(client, session, client.post(url + "/commands/confirm", json=decision))
    assert result["status"] == ("complete" if approve else "cancelled")
    assert client.get(f"{url}/files/{file_id}/download").content == original
    if approve:
        assert len(result["files"]) == 1
        blank = WordDocument(BytesIO(client.get(result["files"][0]["download_url"]).content))
        assert not blank.tables and not blank.paragraphs
    assert client.post(url + "/commands/confirm", json=decision).status_code == 404


def test_two_table_deletions_and_empty_copy_share_one_preview(client, monkeypatch):
    from openpyxl.worksheet.table import Table

    wb = Workbook()
    sheet = wb.active
    sheet.title = "Sales"
    sheet.append(["Item", "Qty", None, "Name", "Amount"])
    sheet.append(["A", 10, None, "B", 20])
    for name, ref in [("X", "A1:B2"), ("Y", "D1:E2")]:
        sheet.add_table(Table(displayName=name, ref=ref))
    buf = BytesIO()
    wb.save(buf)
    sid = client.post("/api/sessions").json()["session_id"]
    url = f"/api/sessions/{sid}"
    file_id = client.post(url + "/files", files=[("files", ("sales.xlsx", buf.getvalue()))]).json()["files"][0]["file_id"]
    args = {"file_id": file_id, "sheet": "Sales"}
    use_fake_groq(monkeypatch,
                  tool_call("copy", "table_contents", dict(args, action="duplicate_empty", table_name="X",
                                                           new_name="BlankX", destination="G1")),
                  tool_call("del1", "table_contents", dict(args, action="delete_with_values", table_name="X")),
                  tool_call("del2", "table_contents", dict(args, action="delete_with_values", table_name="Y")),
                  FakeMessage(content="Created BlankX and removed X and Y."))
    started = client.post(url + "/commands", json={"command": "Make an empty duplicate of X at G1 called BlankX and delete all of tables X and Y."})
    pending = wait_for_command(client, sid, started)
    assert [s["exact"]["table"] for s in pending["confirmation"]["steps"]] == ["X", "X", "Y"]
    assert "BlankX" in pending["confirmation"]["steps"][0]["detail"]
    approved = client.post(url + "/commands/confirm", json={"confirmation_id":pending["confirmation_id"],"confirmed":True})
    result = wait_for_command(client, sid, approved)
    assert result["status"] == "complete"
    output = load_workbook(BytesIO(client.get(result["files"][0]["download_url"]).content)).active
    assert list(output.tables) == ["BlankX"]
    assert [output[c].value for c in ["A2", "D2", "G1", "H1", "G2"]] == [None, None, "Item", "Qty", None]
    assert client.post(url + "/undo").json()["status"] == "undone"
    assert client.get(url + f"/files/{file_id}/download").content == buf.getvalue()


def test_comment_on_successive_workbook_versions(client, monkeypatch):
    sid, file_id, original = upload_workbook(client)
    url = f"/api/sessions/{sid}"
    current = file_id
    for cell in ["A2", "B2"]:
        use_fake_groq(monkeypatch, tool_call("comment", "add_cell_comment", {
            "file_id": current, "sheet": "Employees", "cell": cell, "text": "Please verify",
            "author": "Reviewer",
        }), FakeMessage(content="Added comment."))
        result = wait_for_command(client, sid, client.post(url + "/commands", json={
            "command": f"Comment on {cell}", "scope": {"file_id": current, "kind": "range",
                                                       "sheet": "Employees", "selection": cell},
        }))
        output, = result["files"]
        assert output["file_name"] == "edited-comment.xlsx"
        current = output["file_id"]
    book = load_workbook(BytesIO(client.get(output["download_url"]).content))
    for cell in ["A2", "B2"]:
        note = book["Employees"][cell].comment
        assert (note.text, note.author) == ("Please verify", "Reviewer")
    assert client.get(f"{url}/files/{file_id}/download").content == original


def test_batch_and_formula_changes_share_preview_and_undo(client, monkeypatch):
    sid, fid, original = upload_workbook(client)
    url = f"/api/sessions/{sid}"
    args = {"file_id":fid,"sheet":"Employees"}
    use_fake_groq(monkeypatch,
                  tool_call("fill","batch_cells",dict(args,cell_range="B2:B3",action="series",start=1,step=1)),
                  tool_call("formula","edit_formulas",dict(args,cell_range="C2:C3",action="write",formula="=B2*2")),
                  FakeMessage(content="Filled the series and added formulas."))
    pending = wait_for_command(client,sid,client.post(url+"/commands",json={"command":"Number the rows then double each value in C"}))
    assert [step["exact"]["cell_count"] for step in pending["confirmation"]["steps"]] == [2,2]
    assert pending["confirmation"]["steps"][0]["exact"]["values"][0] == ["B2",30,1]
    assert client.get(f"{url}/files/{fid}/download").content == original
    result = wait_for_command(client,sid,client.post(url+"/commands/confirm",json={"confirmation_id":pending["confirmation_id"],"confirmed":True}))
    ws = load_workbook(BytesIO(client.get(result["files"][0]["download_url"]).content)).active
    assert (ws["B3"].value,ws["C3"].value)==(2,"=B3*2")
    assert client.post(url+"/undo").json()["status"]=="undone"


@pytest.mark.parametrize("approve",[True,False])
def test_three_excel_milestones_in_one_workflow(client,monkeypatch,approve):
    sid,fid,original=upload_workbook(client)
    args={"file_id":fid,"sheet":"Employees"}
    use_fake_groq(monkeypatch,
        tool_call("freeze","grid_layout",dict(args,action="freeze",cell_range="A3")),
        tool_call("sort","query_table",dict(args,action="sort",cell_range="A1:B3",order=[{"column":"Age"}])),
        tool_call("chart","edit_chart",dict(args,action="create",kind="bar",title="Age by name",cell_range="A1:B3")),
        tool_call("validate","range_rule",dict(args,kind="whole",cell_range="B2:B3",threshold=0)),
        FakeMessage(content="Prepared the four workbook edits."))
    url=f"/api/sessions/{sid}"
    result=wait_for_command(client,sid,client.post(url+"/commands",json={
        "command":"Freeze 2 rows, sort employees by age, chart age by name, and require positive whole-number ages."}))
    assert [s["action"] for s in result["confirmation"]["steps"]]==["grid_layout","query_table","edit_chart","range_rule"]
    assert client.get(f"{url}/files/{fid}/download").content==original
    final=wait_for_command(client,sid,client.post(url+"/commands/confirm",json={"confirmation_id":result["confirmation_id"],"confirmed":approve}))
    if approve:
        ws=load_workbook(BytesIO(client.get(final["files"][0]["download_url"]).content))["Employees"]
        assert ws.freeze_panes=="A3" and ws["A2"].value=="Ben" and len(ws._charts)==1
        assert ws.data_validations.dataValidation[0].type=="whole"
        assert client.post(url+"/undo").json()["status"]=="undone"
    else:
        assert final["status"]=="cancelled"
    assert client.get(f"{url}/files/{fid}/download").content==original
