"""Khoá mật khẩu. Chạy bằng run.sh (chỉ mở trên localhost) thì không cần mật khẩu;
mọi nơi khác bắt buộc có APP_PASSWORD trong Secrets, thiếu thì app không mở."""
import hmac
import os
import threading
import time

import streamlit as st

MIN_LENGTH = 16
MAX_FAILURES = 5
LOCK_SECONDS = 300


@st.cache_resource
def _attempts():
    # Dùng chung cho mọi phiên, mở tab mới không được thử lại từ đầu
    return {"lock": threading.Lock(), "failures": 0, "until": 0.0}


def _password():
    try:
        return str(st.secrets["APP_PASSWORD"])
    except (KeyError, FileNotFoundError):
        return ""


def check(entered, password, state, now):
    """Trả về "ok", "wrong" hoặc "locked"."""
    with state["lock"]:
        if now < state["until"]:
            return "locked"
        if hmac.compare_digest(entered.encode(), password.encode()):
            state["failures"] = 0
            return "ok"
        state["failures"] += 1
        if state["failures"] >= MAX_FAILURES:
            state.update(failures=0, until=now + LOCK_SECONDS)
        return "wrong"


def require_login():
    if os.environ.get("APP_LOCAL") == "1" or st.session_state.get("logged_in"):
        return
    password = _password()
    if len(password) < MIN_LENGTH:
        st.error(f"App chưa được cấu hình mật khẩu (APP_PASSWORD, ít nhất {MIN_LENGTH} ký tự) nên đang khoá.")
        st.stop()
    with st.form("login"):
        entered = st.text_input("Mật khẩu", type="password")
        submitted = st.form_submit_button("Đăng nhập", type="primary")
    if submitted:
        outcome = check(entered, password, _attempts(), time.time())
        if outcome == "ok":
            st.session_state["logged_in"] = True
            st.rerun()
        st.error("Mật khẩu không đúng." if outcome == "wrong"
                 else "Nhập sai quá nhiều lần. Thử lại sau 5 phút.")
    st.stop()
