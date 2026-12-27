from __future__ import annotations

import io
import time

from PIL import Image
import pytest
from fastapi.testclient import TestClient

from backend import main


@pytest.fixture
def client():
    with TestClient(main.app) as test_client:
        yield test_client


def create_session(client: TestClient) -> str:
    response = client.post("/api/sessions")
    assert response.status_code == 201
    return response.json()["session_id"]


def test_upload_list_download_and_delete(client: TestClient):
    session_id = create_session(client)
    response = client.post(
        f"/api/sessions/{session_id}/files",
        files=[("files", ("report.csv", b"hello", "text/plain"))],
    )
    assert response.status_code == 201
    uploaded = response.json()["files"][0]
    assert uploaded["file_name"] == "report.csv"
    assert uploaded["size"] == 5
    listed = client.get(f"/api/sessions/{session_id}/files").json()["files"]
    assert len(listed) == 1
    assert {key: listed[0][key] for key in uploaded} == uploaded
    assert listed[0]["is_current"] is True
    assert listed[0]["is_output"] is False

    download = client.get(
        f"/api/sessions/{session_id}/files/{uploaded['file_id']}/download"
    )
    assert download.status_code == 200
    assert download.content == b"hello"
    assert "report.csv" in download.headers["content-disposition"]

    directory = main.sessions[session_id].directory
    assert client.delete(f"/api/sessions/{session_id}").status_code == 204
    assert not directory.exists()
    assert client.get(f"/api/sessions/{session_id}/files").status_code == 404


def test_png_upload_is_kept_in_the_same_session_as_docx(client: TestClient):
    session_id = create_session(client)
    docx = io.BytesIO()
    from docx import Document
    Document().save(docx)
    image = io.BytesIO()
    Image.new("RGB", (2, 2), "blue").save(image, format="PNG")
    response = client.post(f"/api/sessions/{session_id}/files", files=[
        ("files", ("report.docx", docx.getvalue(), "application/vnd.openxmlformats-officedocument.wordprocessingml.document")),
        ("files", ("photo.png", image.getvalue(), "image/png")),
    ])
    assert response.status_code == 201
    assert [item["file_name"] for item in response.json()["files"]] == ["report.docx", "photo.png"]
    assert len(main.sessions[session_id].current_file_ids) == 2


@pytest.mark.parametrize("filename", ["figure.jpg", "figure.jpeg"])
def test_jpeg_extensions_are_uploadable(client: TestClient, filename: str):
    session_id = create_session(client)
    response = client.post(f"/api/sessions/{session_id}/files", files=[
        ("files", (filename, b"image bytes", "image/jpeg")),
    ])
    assert response.status_code == 201
    assert response.json()["files"][0]["file_name"] == filename


def test_remove_selected_file_keeps_other_uploads(client: TestClient):
    session_id = create_session(client)
    response = client.post(
        f"/api/sessions/{session_id}/files",
        files=[
            ("files", ("first.xlsx", b"first", "application/octet-stream")),
            ("files", ("second.csv", b"second", "text/csv")),
        ],
    )
    assert response.status_code == 201
    first, second = response.json()["files"]
    first_path = main.sessions[session_id].files[first["file_id"]].path

    deleted = client.delete(f"/api/sessions/{session_id}/files/{first['file_id']}")
    assert deleted.status_code == 200
    assert deleted.json()["status"] == "deleted"
    assert not first_path.exists()
    assert client.get(f"/api/sessions/{session_id}/files/{first['file_id']}/download").status_code == 404
    remaining = client.get(f"/api/sessions/{session_id}/files").json()["files"]
    assert [item["file_id"] for item in remaining] == [second["file_id"]]
    assert client.get(f"/api/sessions/{session_id}/files/{second['file_id']}/download").content == b"second"


def test_cannot_remove_file_during_active_command(client: TestClient):
    session_id = create_session(client)
    uploaded = client.post(
        f"/api/sessions/{session_id}/files",
        files=[("files", ("first.csv", b"a\n1\n", "text/csv"))],
    ).json()["files"][0]
    main.sessions[session_id].active_command_id = "in-progress"
    response = client.delete(f"/api/sessions/{session_id}/files/{uploaded['file_id']}")
    assert response.status_code == 409
    main.sessions[session_id].active_command_id = None
    assert client.get(f"/api/sessions/{session_id}/files").json()["files"][0]["file_id"] == uploaded["file_id"]


def test_filename_is_sanitized_and_storage_is_isolated(client: TestClient):
    session_a = create_session(client)
    session_b = create_session(client)
    response = client.post(
        f"/api/sessions/{session_a}/files",
        files=[("files", ("../../payroll 😀.csv", b"data", "text/plain"))],
    )
    assert response.status_code == 201
    item = response.json()["files"][0]
    assert "/" not in item["file_name"] and "\\" not in item["file_name"]
    assert client.get(f"/api/sessions/{session_b}/files").json()["files"] == []


@pytest.mark.parametrize("filename", ["program.exe", "notes.txt"])
def test_rejects_unsupported_extension_without_storing_files(client: TestClient, filename):
    session_id = create_session(client)
    response = client.post(
        f"/api/sessions/{session_id}/files",
        files=[
            ("files", ("ok.csv", b"valid", "text/plain")),
            ("files", (filename, b"no", "application/octet-stream")),
        ],
    )
    assert response.status_code == 415
    assert client.get(f"/api/sessions/{session_id}/files").json()["files"] == []
    assert list(main.sessions[session_id].directory.iterdir()) == []


def test_rejects_oversize_file_and_removes_partial_upload(client: TestClient):
    session_id = create_session(client)
    too_large = io.BytesIO(b"x" * (main.MAX_FILE_BYTES + 1))
    response = client.post(
        f"/api/sessions/{session_id}/files",
        files=[("files", ("large.csv", too_large, "text/plain"))],
    )
    assert response.status_code == 413
    assert client.get(f"/api/sessions/{session_id}/files").json()["files"] == []
    assert list(main.sessions[session_id].directory.iterdir()) == []


def test_rejects_batch_over_aggregate_limit_atomically(client: TestClient):
    session_id = create_session(client)
    size = 17 * 1024 * 1024
    response = client.post(
        f"/api/sessions/{session_id}/files",
        files=[
            ("files", (f"{index}.csv", io.BytesIO(bytes([index]) * size), "text/plain"))
            for index in range(6)
        ],
    )
    assert response.status_code == 413
    assert client.get(f"/api/sessions/{session_id}/files").json()["files"] == []
    assert list(main.sessions[session_id].directory.iterdir()) == []


def test_expired_session_is_removed(client: TestClient):
    session_id = create_session(client)
    session = main.sessions[session_id]
    session.touched_at = time.monotonic() - main.SESSION_TTL_SECONDS - 1
    directory = session.directory
    assert client.get(f"/api/sessions/{session_id}/files").status_code == 404
    assert not directory.exists()


def test_home_page_and_health_endpoint(client: TestClient):
    assert client.get("/").status_code == 200
    assert "Drop Excel, CSV, Word, or image files here" in client.get("/").text
    assert client.get("/api/health").json() == {"status": "ok"}


def test_standalone_file_page_origin_can_reach_api(client: TestClient):
    response = client.options(
        "/api/sessions",
        headers={
            "Origin": "null",
            "Access-Control-Request-Method": "POST",
            "Access-Control-Request-Headers": "content-type",
        },
    )
    assert response.status_code == 200
    assert response.headers["access-control-allow-origin"] == "null"
    assert "POST" in response.headers["access-control-allow-methods"]
