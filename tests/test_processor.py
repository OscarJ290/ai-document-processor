import base64
import importlib
import json

import openpyxl
import pytest
import requests

import processor

# Smallest valid PNG (1x1 pixel) and a minimal PDF header; enough for build_message.
PNG_BYTES = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="
)
PDF_BYTES = b"%PDF-1.4\n1 0 obj << /Type /Catalog >> endobj\ntrailer << /Root 1 0 R >>\n%%EOF\n"


class FakeResponse:
    def __init__(self, status_code, body):
        self.status_code = status_code
        self._body = body
        self.text = json.dumps(body)

    def json(self):
        return self._body


@pytest.fixture
def output_dir(tmp_path, monkeypatch):
    out = tmp_path / "output"
    monkeypatch.setattr(processor, "OUTPUT_DIR", out)
    return out


@pytest.fixture
def reload_processor(monkeypatch):
    """Reload the module after the test so MODEL goes back to its normal value."""
    yield lambda: importlib.reload(processor)
    monkeypatch.undo()
    importlib.reload(processor)


# a. build_message


def test_build_message_pdf_uses_document_block(tmp_path):
    f = tmp_path / "invoice.pdf"
    f.write_bytes(PDF_BYTES)
    content = processor.build_message(f)[0]["content"]
    assert content[0]["type"] == "document"
    assert content[0]["source"]["media_type"] == "application/pdf"
    assert base64.b64decode(content[0]["source"]["data"]) == PDF_BYTES
    assert content[1]["type"] == "text"


def test_build_message_png_uses_image_block(tmp_path):
    f = tmp_path / "receipt.png"
    f.write_bytes(PNG_BYTES)
    content = processor.build_message(f, "totals only")[0]["content"]
    assert content[0]["type"] == "image"
    assert content[0]["source"]["media_type"] == "image/png"
    assert "Extraction focus: totals only" in content[1]["text"]


def test_build_message_txt_sends_plain_text(tmp_path):
    f = tmp_path / "note.txt"
    f.write_text("Invoice 42, total 100 USD", encoding="utf-8")
    message = processor.build_message(f)[0]
    assert isinstance(message["content"], str)
    assert "Invoice 42, total 100 USD" in message["content"]


# b. and c. response parsing


@pytest.mark.parametrize(
    "raw",
    [
        '```json\n{"document_type": "invoice", "total": 100}\n```',
        '```\n{"document_type": "invoice", "total": 100}\n```',
        '{"document_type": "invoice", "total": 100}',
    ],
)
def test_fenced_or_plain_json_is_parsed(tmp_path, monkeypatch, raw):
    f = tmp_path / "invoice.txt"
    f.write_text("Invoice", encoding="utf-8")
    monkeypatch.setattr(processor, "call_claude", lambda messages, system="": raw)
    data = processor.process_file(f)
    assert data["document_type"] == "invoice"
    assert data["total"] == 100
    assert data["_source_file"] == "invoice.txt"
    assert "raw_extraction" not in data


def test_uppercase_json_fence_is_stripped():
    # The old lstrip("```json") left "JSON" in place and parsing failed.
    raw = '```JSON\n{"json_key": 1}\n```'
    assert json.loads(processor.strip_code_fence(raw)) == {"json_key": 1}


def test_non_json_response_goes_to_raw_extraction(tmp_path, monkeypatch):
    f = tmp_path / "note.txt"
    f.write_text("hello", encoding="utf-8")
    monkeypatch.setattr(processor, "call_claude", lambda messages, system="": "Sorry, I cannot read this.")
    data = processor.process_file(f)
    assert data["raw_extraction"] == "Sorry, I cannot read this."
    assert data["_source_file"] == "note.txt"


# d. one failing file does not stop the batch


def test_batch_keeps_going_when_one_file_fails(tmp_path, monkeypatch, output_dir):
    folder = tmp_path / "docs"
    folder.mkdir()
    for name in ("a.txt", "b.txt", "c.txt"):
        (folder / name).write_text(name, encoding="utf-8")

    def fake_call(messages, system=""):
        if "b.txt" in messages[0]["content"]:
            raise RuntimeError("boom")
        return '{"document_type": "note"}'

    monkeypatch.setattr(processor, "call_claude", fake_call)
    exit_code = processor.main([str(folder)])

    assert exit_code == 1
    results = json.loads(next(output_dir.glob("*.json")).read_text(encoding="utf-8"))
    assert [r["_source_file"] for r in results] == ["a.txt", "b.txt", "c.txt"]
    assert results[1]["_error"] == "RuntimeError: boom"
    for r in (results[0], results[2]):
        assert r["document_type"] == "note"
        assert "_error" not in r


def test_batch_exits_zero_when_all_files_succeed(tmp_path, monkeypatch, output_dir, capsys):
    f = tmp_path / "a.txt"
    f.write_text("a", encoding="utf-8")
    monkeypatch.setattr(processor, "call_claude", lambda messages, system="": "{}")
    assert processor.main([str(f)]) == 0
    assert "Processed 1 document(s): 1 ok, 0 failed" in capsys.readouterr().out


# e. ANTHROPIC_MODEL


def test_anthropic_model_env_sets_model_in_payload(monkeypatch, reload_processor):
    monkeypatch.setenv("ANTHROPIC_MODEL", "claude-test-model")
    monkeypatch.setenv("ANTHROPIC_API_KEY", "sk-ant-test-not-real")
    module = reload_processor()
    sent = {}

    def fake_post(url, headers=None, json=None, timeout=None):
        sent.update(json)
        return FakeResponse(200, {"content": [{"type": "text", "text": "{}"}], "stop_reason": "end_turn"})

    monkeypatch.setattr(requests, "post", fake_post)
    module.call_claude([{"role": "user", "content": "hi"}])
    assert module.MODEL == "claude-test-model"
    assert sent["model"] == "claude-test-model"


def test_default_model_when_env_not_set(monkeypatch, reload_processor):
    monkeypatch.delenv("ANTHROPIC_MODEL", raising=False)
    monkeypatch.setattr("dotenv.load_dotenv", lambda *a, **k: False)  # ignore any local .env
    module = reload_processor()
    assert module.MODEL == "claude-sonnet-5-5"


# ANTHROPIC_TIMEOUT


def sent_timeout(monkeypatch):
    """Call Claude with a fake requests.post and return the timeout it received."""
    monkeypatch.setenv("ANTHROPIC_API_KEY", "sk-ant-test-not-real")
    sent = {}

    def fake_post(url, headers=None, json=None, timeout=None):
        sent["timeout"] = timeout
        return FakeResponse(200, {"content": [{"type": "text", "text": "{}"}], "stop_reason": "end_turn"})

    monkeypatch.setattr(requests, "post", fake_post)
    processor.call_claude([{"role": "user", "content": "hi"}])
    return sent["timeout"]


def test_default_timeout_is_300_seconds(monkeypatch):
    monkeypatch.delenv("ANTHROPIC_TIMEOUT", raising=False)
    assert sent_timeout(monkeypatch) == 300


@pytest.mark.parametrize("raw, expected", [("45", 45.0), ("600", 600.0), ("1.5", 1.5)])
def test_anthropic_timeout_env_changes_timeout(monkeypatch, raw, expected):
    monkeypatch.setenv("ANTHROPIC_TIMEOUT", raw)
    assert sent_timeout(monkeypatch) == expected


@pytest.mark.parametrize("raw", ["abc", "300s", "", "0", "-5", "nan", "inf"])
def test_invalid_timeout_fails_before_any_request(monkeypatch, raw):
    # The autouse block_network fixture raises RuntimeError if a request is made.
    monkeypatch.setenv("ANTHROPIC_API_KEY", "sk-ant-test-not-real")
    monkeypatch.setenv("ANTHROPIC_TIMEOUT", raw)
    with pytest.raises(ValueError, match="ANTHROPIC_TIMEOUT must be a positive number"):
        processor.call_claude([{"role": "user", "content": "hi"}])


def test_invalid_timeout_stops_the_run_without_output(tmp_path, monkeypatch, output_dir, caplog):
    f = tmp_path / "a.txt"
    f.write_text("a", encoding="utf-8")
    calls = []
    monkeypatch.setattr(processor, "call_claude", lambda messages, system="": calls.append(1) or "{}")
    monkeypatch.setenv("ANTHROPIC_TIMEOUT", "abc")
    assert processor.main([str(f)]) == 1
    assert calls == []
    assert not output_dir.exists()
    assert "ANTHROPIC_TIMEOUT must be a positive number of seconds, got 'abc'." in caplog.text


# f. missing API key


def test_missing_api_key_raises_environment_error(monkeypatch):
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    with pytest.raises(EnvironmentError):
        processor.call_claude([{"role": "user", "content": "hi"}])


# call_claude error and response handling


def test_http_error_includes_status_and_api_message_but_not_key(monkeypatch):
    key = "sk-ant-test-secret-value"
    monkeypatch.setenv("ANTHROPIC_API_KEY", key)
    body = {"type": "error", "error": {"type": "invalid_request_error", "message": "max_tokens is too large"}}
    monkeypatch.setattr(requests, "post", lambda *a, **k: FakeResponse(400, body))
    with pytest.raises(requests.HTTPError) as exc:
        processor.call_claude([{"role": "user", "content": "hi"}])
    message = str(exc.value)
    assert "400" in message
    assert "max_tokens is too large" in message
    assert key not in message


def test_text_is_read_after_thinking_block(monkeypatch):
    monkeypatch.setenv("ANTHROPIC_API_KEY", "sk-ant-test-not-real")
    body = {
        "content": [{"type": "thinking", "thinking": ""}, {"type": "text", "text": '{"ok": true}'}],
        "stop_reason": "end_turn",
    }
    monkeypatch.setattr(requests, "post", lambda *a, **k: FakeResponse(200, body))
    assert processor.call_claude([{"role": "user", "content": "hi"}]) == '{"ok": true}'


# g. save_outputs


def test_save_outputs_writes_json_and_xlsx(output_dir):
    results = [
        {"document_type": "invoice", "vendor": {"name": "ACME"}, "items": [1, 2], "_source_file": "a.pdf"},
        {"_source_file": "b.pdf", "_error": "RuntimeError: boom"},
    ]
    paths = processor.save_outputs(results, label="test")

    assert paths["json"].parent == output_dir
    assert json.loads(paths["json"].read_text(encoding="utf-8")) == results

    ws = openpyxl.load_workbook(paths["xlsx"])["Extracted Data"]
    header = [c.value for c in ws[1]]
    assert {"document_type", "vendor.name", "items", "_source_file", "_error"} <= set(header)
    assert ws.max_row == 3
    row = dict(zip(header, [c.value for c in ws[2]]))
    assert row["vendor.name"] == "ACME"
    assert row["items"] == "1, 2"


# h. unsupported and hidden files are skipped


def test_unsupported_and_hidden_files_are_skipped(tmp_path, monkeypatch, output_dir):
    folder = tmp_path / "docs"
    folder.mkdir()
    (folder / "contract.docx").write_bytes(b"PK\x03\x04 not really a docx")
    (folder / ".hidden.txt").write_text("secret", encoding="utf-8")
    (folder / "note.txt").write_text("note", encoding="utf-8")
    calls = []

    def fake_call(messages, system=""):
        calls.append(messages)
        return "{}"

    monkeypatch.setattr(processor, "call_claude", fake_call)
    assert processor.main([str(folder)]) == 0

    assert len(calls) == 1
    assert "note" in calls[0][0]["content"]
    results = json.loads(next(output_dir.glob("*.json")).read_text(encoding="utf-8"))
    assert [r["_source_file"] for r in results] == ["note.txt"]


def test_single_unsupported_file_is_reported_as_failure(tmp_path, monkeypatch, output_dir):
    f = tmp_path / "sheet.xlsx"
    f.write_bytes(b"PK\x03\x04")
    calls = []
    monkeypatch.setattr(processor, "call_claude", lambda messages, system="": calls.append(1) or "{}")
    assert processor.main([str(f)]) == 1
    assert calls == []
    results = json.loads(next(output_dir.glob("*.json")).read_text(encoding="utf-8"))
    assert results[0]["_error"].startswith("ValueError: unsupported file type")
