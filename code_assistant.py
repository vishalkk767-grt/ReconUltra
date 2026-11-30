"""
Code Assistant (suggest-only) for Jarvis Ultra
-----------------------------------------------
Sidebar chatbot that reads the app's own source files and suggests bug fixes / improvements.
It NEVER edits files. It only replies with suggested code that you copy and apply yourself.
Only source code is sent to the API - uploaded invoice data is never sent.
"""

import os
import streamlit as st
import anthropic

# Files the assistant is allowed to read (relative to the repo root)
CODE_FILES = ["app.py", "recon_engine.py", "requirements.txt", "README.md"]
MODEL = "claude-sonnet-5-5"

SYSTEM_PROMPT = """You are the code assistant for 'Jarvis Ultra', a Streamlit GST reconciliation tool
(Purchase Register vs GSTR-2B). The full source code is given below.

Rules:
- You are SUGGEST-ONLY. You cannot edit files. Show fixes as small, clear code snippets,
  and always say which file and which function/section to change.
- Prefer minimal changes. Do not rewrite whole files unless asked.
- Explain the cause of a bug in 1-3 simple lines before the fix.
- If you are not sure, say so and ask for the exact error message / traceback.
- Reply in the same language style as the user (Hinglish or English).

SOURCE CODE:
{code}
"""


@st.cache_data(show_spinner=False)
def load_code() -> str:
    parts = []
    base = os.path.dirname(os.path.abspath(__file__))
    for name in CODE_FILES:
        path = os.path.join(base, name)
        if os.path.exists(path):
            with open(path, "r", encoding="utf-8") as f:
                parts.append(f"\n===== FILE: {name} =====\n{f.read()}")
    return "\n".join(parts) if parts else "(no source files found)"


def _check_password() -> bool:
    """Optional: set ASSISTANT_PASSWORD in Streamlit secrets to protect API usage."""
    pwd = st.secrets.get("ASSISTANT_PASSWORD", "")
    if not pwd:
        return True
    if st.session_state.get("assistant_ok"):
        return True
    entered = st.text_input("Assistant password", type="password", key="assistant_pwd")
    if entered and entered == pwd:
        st.session_state["assistant_ok"] = True
        st.rerun()
    elif entered:
        st.error("Wrong password")
    return False


def render_code_assistant():
    """Call this inside `with st.sidebar:` in app.py."""
    with st.expander("🛠️ Code Assistant (suggest-only)"):
        api_key = st.secrets.get("ANTHROPIC_API_KEY", "")
        if not api_key:
            st.warning("Add ANTHROPIC_API_KEY in Streamlit secrets to enable this.")
            return
        if not _check_password():
            return

        st.caption("Reads this app's code and suggests fixes. It never edits files, "
                   "and your invoice data is never sent.")

        if "ca_history" not in st.session_state:
            st.session_state.ca_history = []

        for m in st.session_state.ca_history:
            with st.chat_message(m["role"]):
                st.markdown(m["content"])

        if st.button("Clear chat", key="ca_clear"):
            st.session_state.ca_history = []
            st.rerun()

        question = st.chat_input("Ask about a bug or improvement...", key="ca_input")
        if question:
            st.session_state.ca_history.append({"role": "user", "content": question})
            with st.chat_message("user"):
                st.markdown(question)

            client = anthropic.Anthropic(api_key=api_key)
            with st.chat_message("assistant"):
                placeholder = st.empty()
                text = ""
                try:
                    with client.messages.stream(
                        model=MODEL,
                        max_tokens=2000,
                        system=SYSTEM_PROMPT.format(code=load_code()),
                        messages=st.session_state.ca_history[-10:],
                    ) as stream:
                        for chunk in stream.text_stream:
                            text += chunk
                            placeholder.markdown(text)
                except Exception as e:
                    text = f"Assistant error: {e}"
                    placeholder.error(text)
            st.session_state.ca_history.append({"role": "assistant", "content": text})
