"""Streamlit entry point for Nooyeseh."""

from __future__ import annotations

import logging
import os
from typing import Any

import streamlit as st
from google import genai

from core import build_contract_prompt, create_docx_bytes, validate_contract_input


logging.basicConfig(level=logging.INFO)
LOGGER = logging.getLogger("nooyeseh")
DEFAULT_MODEL = "gemini-3.8-flash"

st.set_page_config(
    page_title="نویسه | دستیار پیش‌نویس قرارداد",
    page_icon=":material/article:",
    layout="wide",
    initial_sidebar_state="expanded",
)


CUSTOM_CSS = r"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Vazirmatn:wght@300;400;500;600;700;800&display=swap');
:root {
  --bg: #0F1420; --surface: #1A2232; --surface-2: #232D42;
  --line: #2E3A55; --text: #F2F5FA; --muted: #8FA0BF;
  --accent: #19C37D; --gold: #F5B942; --danger: #F26D6D; --info: #4EA8F5;
}
html, body, [class*="css"], button, input, textarea, select {
  font-family: 'Vazirmatn', Tahoma, sans-serif !important;
}
.stApp { background: radial-gradient(circle at 85% 0%, #1c2b43 0%, var(--bg) 42%); color: var(--text); }
[data-testid="stAppViewContainer"] { direction: rtl; }
[data-testid="stMainBlockContainer"] { max-width: 1120px; padding-top: 2rem; padding-bottom: 3rem; }
[data-testid="stSidebar"] { background: rgba(15, 20, 32, .94); border-left: 1px solid var(--line); }
[data-testid="stMarkdownContainer"], label, p, h1, h2, h3, h4 { text-align: right; }
.hero { padding: 1.7rem 1.8rem; border: 1px solid var(--line); border-radius: 22px;
  background: linear-gradient(120deg, rgba(35,45,66,.96), rgba(26,34,50,.92));
  box-shadow: 0 18px 55px rgba(0,0,0,.18); margin-bottom: 1.4rem; }
.hero-kicker { color: var(--accent); font-size: .82rem; font-weight: 700; letter-spacing: .02em; }
.hero h1 { margin: .45rem 0 .3rem; color: var(--text); font-size: clamp(2rem, 4vw, 2.8rem); font-weight: 800; }
.hero p { color: var(--muted); margin: 0; font-size: 1rem; }
.panel { background: rgba(26,34,50,.88); border: 1px solid var(--line); border-radius: 18px; padding: 1.15rem 1.2rem; }
.section-title { color: var(--text); font-weight: 700; font-size: 1.08rem; margin-bottom: .35rem; }
.section-subtitle { color: var(--muted); font-size: .88rem; margin-bottom: .9rem; }
div[data-testid="stForm"] { background: rgba(26,34,50,.88); border: 1px solid var(--line); border-radius: 18px; padding: 1.25rem; }
.stTextInput input, .stTextArea textarea, .stNumberInput input, div[data-baseweb="select"] > div {
  background: #111a2a !important; color: var(--text) !important; border-color: var(--line) !important;
  border-radius: 11px !important; text-align: right !important;
}
.stTextArea textarea { direction: rtl !important; line-height: 1.9 !important; }
.stButton > button, div[data-testid="stFormSubmitButton"] > button, .stDownloadButton > button {
  border: 0 !important; border-radius: 12px !important; min-height: 46px; font-weight: 700;
  background: linear-gradient(100deg, #159b68, #19C37D) !important; color: #071b13 !important;
}
.stButton > button:hover, div[data-testid="stFormSubmitButton"] > button:hover, .stDownloadButton > button:hover { filter: brightness(1.08); }
.stAlert { border-radius: 12px; }
.small-note { color: var(--muted); font-size: .82rem; line-height: 1.9; }
hr { border-color: var(--line); }
footer { visibility: hidden; }
</style>
"""

st.markdown(CUSTOM_CSS, unsafe_allow_html=True)


def get_api_key() -> str:
    """Read the API key without crashing when Streamlit secrets are absent."""
    key = os.getenv("GEMINI_API_KEY", "").strip()
    if key:
        return key
    try:
        key = str(st.secrets.get("GEMINI_API_KEY", "")).strip()
    except Exception:
        key = ""
    return key


def get_model_name() -> str:
    return os.getenv("GEMINI_MODEL", DEFAULT_MODEL).strip() or DEFAULT_MODEL


def generate_contract(prompt: str, api_key: str, model_name: str) -> str:
    """Call Gemini and return non-empty plain text."""
    client_kwargs: dict[str, Any] = {"api_key": api_key}
    # نشانی پایهٔ جایگزین فقط برای اجرای آزمایشی یا سرویس سازگار محلی
    base_url = os.getenv("GEMINI_BASE_URL", "").strip()
    if base_url:
        client_kwargs["http_options"] = {"base_url": base_url}
    client = genai.Client(**client_kwargs)
    response = client.models.generate_content(model=model_name, contents=prompt)
    generated_text = getattr(response, "text", None)
    if not isinstance(generated_text, str) or not generated_text.strip():
        raise RuntimeError("پاسخ مدل خالی بود. لطفاً دوباره تلاش کنید.")
    return generated_text.strip()


st.markdown(
    """
    <section class="hero">
      <div class="hero-kicker">دستیار هوشمند اسناد کسب‌وکار</div>
      <h1>نویسه</h1>
      <p>اطلاعات پایه را وارد کنید؛ پیش‌نویس فارسی قرارداد را دریافت و در قالب Word ویرایش کنید.</p>
    </section>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.markdown("### راهنمای استفاده")
    st.markdown(
        "۱. نوع قرارداد را انتخاب کنید.\n\n"
        "۲. نام طرفین، موضوع و مبلغ را وارد کنید.\n\n"
        "۳. پیش‌نویس را بسازید، متن را بازبینی و در صورت نیاز ویرایش کنید.\n\n"
        "۴. نسخه Word را دریافت کنید."
    )
    st.divider()
    st.markdown("**مدل فعال**")
    st.code(get_model_name(), language="text")
    if not get_api_key():
        st.warning("کلید Gemini تنظیم نشده است. برای راه‌اندازی، بخش تنظیم کلید در README را ببینید.")
    st.caption("اطلاعات قرارداد برای تولید متن به سرویس Gemini ارسال می‌شود. داده حساس غیرضروری وارد نکنید.")

st.markdown('<div class="section-title">اطلاعات قرارداد</div>', unsafe_allow_html=True)
st.markdown(
    '<div class="section-subtitle">فیلدهای ستاره‌دار برای تولید پیش‌نویس ضروری هستند. اطلاعات تکمیلیِ ناموجود در فایل نهایی جای خالی خواهند داشت.</div>',
    unsafe_allow_html=True,
)

with st.form("contract_form", clear_on_submit=False):
    left, right = st.columns(2)
    with left:
        contract_type = st.selectbox(
            "نوع قرارداد",
            ["قرارداد فریلنسری", "قرارداد فروشگاه اینترنتی"],
        )
        party_a = st.text_input("نام طرف اول / کارفرما *", placeholder="مثلاً: شرکت نمونه")
        amount = st.number_input("مبلغ قرارداد (تومان)", min_value=0, step=100000, value=0)
    with right:
        party_b = st.text_input("نام طرف دوم / مجری *", placeholder="مثلاً: نام و نام خانوادگی")
        subject = st.text_input("موضوع قرارداد *", placeholder="مثلاً: طراحی و پیاده‌سازی وب‌سایت")
        st.markdown('<div class="small-note">مبلغ صفر نیز قابل ثبت است؛ واحد مبلغ در متن قرارداد تومان خواهد بود.</div>', unsafe_allow_html=True)

    submitted = st.form_submit_button("ساخت پیش‌نویس قرارداد", use_container_width=True)

if "contract_editor" not in st.session_state:
    st.session_state.contract_editor = ""

if submitted:
    try:
        validate_contract_input(contract_type, party_a, party_b, subject, amount)
    except ValueError as exc:
        st.warning(str(exc))
    else:
        api_key = get_api_key()
        if not api_key:
            st.error("کلید API گوگل تنظیم نشده است. آن را در متغیر محیطی GEMINI_API_KEY یا فایل .streamlit/secrets.toml قرار دهید.")
        else:
            prompt = build_contract_prompt(contract_type, party_a, party_b, subject, amount)
            with st.spinner("در حال آماده‌سازی پیش‌نویس..."):
                try:
                    result = generate_contract(prompt, api_key, get_model_name())
                    st.session_state.contract_editor = result
                    st.success("پیش‌نویس آماده شد. متن را بررسی و در صورت نیاز ویرایش کنید.")
                except Exception as exc:
                    LOGGER.exception("Contract generation failed")
                    st.error("تولید پیش‌نویس انجام نشد. اتصال اینترنت، اعتبار کلید API و دسترسی مدل را بررسی کنید.")
                    st.caption(f"نوع خطا: {type(exc).__name__}. جزئیات فنی در ترمینال اجرای برنامه ثبت شده است.")

st.divider()
st.markdown('<div class="section-title">پیش‌نویس و خروجی</div>', unsafe_allow_html=True)
st.markdown(
    '<div class="section-subtitle">متن تولیدشده قابل ویرایش است. فایل Word از همین متنِ ویرایش‌شده ساخته می‌شود.</div>',
    unsafe_allow_html=True,
)

if st.session_state.contract_editor:
    contract_text = st.text_area(
        "متن قرارداد",
        key="contract_editor",
        height=440,
        help="پیش از دانلود، نام‌ها، مبلغ، تاریخ‌ها و همه بندها را کنترل کنید.",
    )
    try:
        docx_data = create_docx_bytes(contract_text)
        st.download_button(
            label="دریافت فایل Word",
            data=docx_data,
            file_name="pishnevis-gharardad.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
    except ValueError as exc:
        st.warning(str(exc))
    st.caption("فایل Word با جهت راست‌به‌چپ و فونت Vazirmatn تنظیم می‌شود؛ در صورت نصب نبودن فونت در سیستم، Word از فونت جایگزین استفاده می‌کند.")
else:
    st.info("پس از ساخت پیش‌نویس، متن قرارداد در این بخش نمایش داده می‌شود.")

st.divider()
st.markdown(
    '<div class="small-note"><strong>یادآوری حقوقی:</strong> خروجی این برنامه صرفاً پیش‌نویس متنی است و صحت حقوقی، تناسب با قانون حاکم یا کفایت بندها را تضمین نمی‌کند. پیش از امضا، متن را با شرایط واقعی معامله تطبیق دهید و از متخصص حقوقی واجد صلاحیت کمک بگیرید.</div>',
    unsafe_allow_html=True,
)
