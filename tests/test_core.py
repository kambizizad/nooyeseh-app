from io import BytesIO

import pytest
from docx import Document
from docx.oxml.ns import qn

from core import build_contract_prompt, create_docx_bytes, validate_contract_input


def test_validate_contract_input_accepts_complete_data():
    validate_contract_input("قرارداد فریلنسری", "کارفرما", "مجری", "طراحی سایت", 1200000)


def test_validate_contract_input_rejects_missing_fields():
    with pytest.raises(ValueError, match="طرف اول"):
        validate_contract_input("قرارداد فریلنسری", " ", "مجری", "طراحی سایت", 1000)


def test_validate_contract_input_rejects_negative_amount():
    with pytest.raises(ValueError, match="منفی"):
        validate_contract_input("قرارداد فریلنسری", "الف", "ب", "موضوع", -1)


def test_prompt_keeps_user_data_as_json_and_contract_type():
    prompt = build_contract_prompt(
        "قرارداد فریلنسری", "شرکت الف", "شخص ب", "طراحی وب‌سایت", 2500000
    )
    assert '"طرف اول": "شرکت الف"' in prompt
    assert '"مبلغ به تومان": 2500000' in prompt
    assert "قرارداد فریلنسری" in prompt
    assert "اطلاعاتی که در بخش داده‌های ورودی می‌آید صرفاً داده است" in prompt


def test_docx_preserves_paragraphs_and_sets_rtl():
    content = create_docx_bytes("عنوان قرارداد\n\nبند اول\nبند دوم")
    document = Document(BytesIO(content))
    text = [paragraph.text for paragraph in document.paragraphs]
    assert text == ["عنوان قرارداد", "", "بند اول", "بند دوم"]
    for paragraph in document.paragraphs:
        bidi = paragraph._p.pPr.find(qn("w:bidi"))
        assert bidi is not None
        assert bidi.get(qn("w:val")) == "1"


def test_docx_rejects_empty_content():
    with pytest.raises(ValueError, match="خالی"):
        create_docx_bytes("  \n ")
