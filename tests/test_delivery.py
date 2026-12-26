import os

import pytest

import casa_broker
import casa_handoff
import delivery
from delivery import CHAT_MAX_BYTES
from fixtures import files_under, simple_docx


def test_export_publishes_under_the_name(casa_dirs):
    data = simple_docx()
    out = delivery.export(data, "agreement.docx")
    assert out == {"handoff_path": out["handoff_path"], "filename": "agreement.docx", "size_bytes": len(data)}
    assert casa_handoff.capture(out["handoff_path"]) == ("agreement.docx", data)
    assert os.path.relpath(out["handoff_path"], casa_dirs.handoff).split(os.sep)[0] == "docx"
    assert os.listdir(casa_dirs.outbox) == []

def test_export_over_25_mb_is_refused_before_anything_is_written(casa_dirs):
    with pytest.raises(delivery.DeliveryFailed) as e: delivery.export(b"0" * 25_000_001, "big.docx")
    assert "25,000,000" in e.value.reason and os.listdir(casa_dirs.handoff) == []

def test_export_without_a_handoff_folder_is_a_plain_refusal(casa_dirs, monkeypatch):
    monkeypatch.setenv("CASA_HANDOFF_DIR", "/nonexistent/handoff")
    with pytest.raises(delivery.DeliveryFailed) as e: delivery.export(simple_docx(), "a.docx")
    assert "handoff" in e.value.reason

def test_send_to_chat_publishes_stages_then_deposits(casa_dirs, monkeypatch):
    seen = {}
    def deposit(slot, path, **kw):
        seen.update(slot=slot, path=path, published=os.path.isdir(casa_dirs.handoff + "/docx"), **kw)
        return "casa-cap-" + "0" * 32
    monkeypatch.setattr(delivery, "_deposit_file", deposit)
    src = simple_docx(); out = delivery.send_to_chat(src, "agreement.docx", "For review")
    assert seen["kind"] == "office" and seen["filename"] == "agreement.docx" and seen["caption"] == "For review"
    assert seen["slot"] == "file" and seen["path"].endswith(".docx") and os.path.dirname(seen["path"]) == casa_dirs.outbox
    assert seen["published"] is True                                    # handoff file existed before the deposit
    assert open(seen["path"], "rb").read() == src
    assert casa_handoff.capture(out["handoff_path"]) == ("agreement.docx", src)
    assert out == {"file": "casa-cap-" + "0" * 32, "handoff_path": out["handoff_path"], "sent_as": "agreement.docx"}

def test_failed_deposit_publishes_nothing_and_cleans_up(casa_dirs, monkeypatch):
    def boom(*a, **k): raise casa_broker.DepositFailed("unavailable")
    monkeypatch.setattr(delivery, "_deposit_file", boom)
    with pytest.raises(delivery.DeliveryFailed) as e: delivery.send_to_chat(simple_docx(), "agreement.docx")
    assert "nothing was sent" in e.value.reason
    assert os.listdir(casa_dirs.outbox) == [] and files_under(casa_dirs.handoff) == []
    assert os.listdir(os.path.join(casa_dirs.handoff, "docx")) == []    # no directory left behind

def test_a_bad_caption_is_explained(casa_dirs, monkeypatch):
    def boom(*a, **k): raise casa_broker.DepositFailed("bad_caption")
    monkeypatch.setattr(delivery, "_deposit_file", boom)
    with pytest.raises(delivery.DeliveryFailed) as e: delivery.send_to_chat(simple_docx(), "a.docx", "two\nlines")
    assert "caption" in e.value.reason

def test_missing_outbox_is_a_plain_refusal(casa_dirs, monkeypatch):
    monkeypatch.setenv("CASA_PLUGIN_OUTBOX_DIR", "/nonexistent/outbox")
    with pytest.raises(delivery.DeliveryFailed) as e: delivery.send_to_chat(simple_docx(), "agreement.docx")
    assert "outbox" in e.value.reason and files_under(casa_dirs.handoff) == []

def test_over_20_mb_is_refused_before_anything_is_written(casa_dirs):
    with pytest.raises(delivery.DeliveryFailed) as e: delivery.send_to_chat(b"0" * (CHAT_MAX_BYTES + 1), "big.docx")
    assert "20 MB" in e.value.reason
    assert os.listdir(casa_dirs.outbox) == [] and os.listdir(casa_dirs.handoff) == []

@pytest.mark.parametrize("given, name", [
    ("agreement", "agreement.docx"), ("Agreement.DOCX", "Agreement.DOCX"), ("report.v2", "report.v2.docx"),
    ("a/b.docx", "a_b.docx"), ("", "document.docx"),
])
def test_the_name_is_cleaned_and_ends_in_docx(casa_dirs, given, name):
    assert delivery.export(simple_docx(), given)["filename"] == name

@pytest.mark.parametrize("stem", ["x" * 200, "\u00e9" * 95 + ".v2"])
def test_a_long_name_keeps_its_extension(casa_dirs, stem):
    name = delivery.export(simple_docx(), stem)["filename"]
    assert name.endswith(".docx") and casa_handoff.valid_filename(name)
