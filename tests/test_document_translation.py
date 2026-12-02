"""
Unit Tests for Document Translation Service
Verifies TXT and PDF text extraction, sequential chunk translation,
and error handling on image-only/empty documents.
"""

import io
import os
import tempfile
import torch
try:
    import pymupdf
except ImportError:
    pymupdf = None
from fastapi import UploadFile, HTTPException
import pytest

from backend.app.core.config import settings
from backend.app.services import document_service
from backend.app.services.document_service import extract_text_from_file, translate_document
from backend.app.services.custom_multilingual_service import custom_multilingual_engine
from ml_lab.custom_transformer.modern_transformer import ModernSeq2SeqTransformer, ModernTransformerConfig
from ml_lab.tokenizer import MultilingualSubwordTokenizer


@pytest.fixture(scope="module", autouse=True)
def ensure_engine_loaded_for_docs():
    """Ensures an engine checkpoint is loaded for document tests even in clean checkouts without Git LFS weights."""
    if custom_multilingual_engine.is_loaded or os.path.exists(settings.CHECKPOINT_PATH):
        yield
        return

    tok_path = settings.TOKENIZER_PATH
    tok = MultilingualSubwordTokenizer.load(tok_path)
    cfg = ModernTransformerConfig.modern_small(vocab_size=tok.vocab_size)
    cfg.num_encoder_layers = 2
    cfg.num_decoder_layers = 2
    cfg.d_model = 64
    cfg.n_heads = 4
    cfg.d_ff = 128
    model = ModernSeq2SeqTransformer(cfg)

    tmp_ckpt = tempfile.NamedTemporaryFile(suffix=".pt", delete=False)
    tmp_ckpt.close()
    torch.save({
        "epoch": 0,
        "global_step": 1,
        "best_val_loss": 5.0,
        "model_state_dict": model.state_dict(),
        "config": {**cfg.__dict__, "model_type": "modern"},
        "tokenizer_path": tok_path,
        "train_loss_history": [5.5, 5.0],
        "val_loss_history": [5.2, 5.0],
    }, tmp_ckpt.name)

    orig_ckpt = custom_multilingual_engine.checkpoint_path
    custom_multilingual_engine.checkpoint_path = tmp_ckpt.name
    custom_multilingual_engine.load_model()
    try:
        yield
    finally:
        custom_multilingual_engine.checkpoint_path = orig_ckpt
        custom_multilingual_engine.model = None
        custom_multilingual_engine.is_loaded = False
        if os.path.exists(tmp_ckpt.name):
            os.remove(tmp_ckpt.name)


def create_dummy_pdf(text: str) -> bytes:
    """Generates an in-memory PDF with specified text."""
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((50, 72), text)
    pdf_bytes = doc.tobytes()
    doc.close()
    return pdf_bytes


def test_txt_document_extraction_and_translation():
    content = "Hello world.\n\nTranslateMe is an open-source neural machine translation system.".encode("utf-8")
    upload_file = UploadFile(filename="sample.txt", file=io.BytesIO(content))

    paragraphs = extract_text_from_file(upload_file, content)
    assert len(paragraphs) == 2
    assert "Hello world." in paragraphs[0]

    translated_doc, latency = translate_document(paragraphs, source_lang="en", target_lang="hi")
    assert isinstance(translated_doc, str)
    assert latency >= 0.0


@pytest.mark.skipif(pymupdf is None, reason="pymupdf not installed")
def test_pdf_document_extraction_and_translation():
    pdf_content = create_dummy_pdf("Deep learning enables artificial intelligence systems to learn representations.")
    upload_file = UploadFile(filename="test.pdf", file=io.BytesIO(pdf_content))

    paragraphs = extract_text_from_file(upload_file, pdf_content)
    assert len(paragraphs) >= 1
    assert "Deep learning" in paragraphs[0]

    translated_doc, latency = translate_document(paragraphs, source_lang="en", target_lang="ta")
    assert isinstance(translated_doc, str)
    assert latency >= 0.0


def test_missing_pymupdf_raises_503_for_pdf(monkeypatch):
    monkeypatch.setattr(document_service, "pymupdf", None)
    upload_file = UploadFile(filename="test.pdf", file=io.BytesIO(b"%PDF-1.4"))
    with pytest.raises(HTTPException) as excinfo:
        extract_text_from_file(upload_file, b"%PDF-1.4")
    assert excinfo.value.status_code == 503


def test_empty_document_raises_http_exception():
    upload_file = UploadFile(filename="empty.txt", file=io.BytesIO(b""))
    with pytest.raises(HTTPException) as excinfo:
        extract_text_from_file(upload_file, b"")
    assert excinfo.value.status_code == 400
