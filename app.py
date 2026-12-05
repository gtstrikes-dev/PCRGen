"""Streamlit web version (single user). Secrets: GEMINI_API_KEY, optional APP_PASSWORD."""
import io
import json
import inspect
import os
from pathlib import Path

import streamlit as st

import prompts
import transcript_tool as t

st.set_page_config(page_title="Transcript to Inventory", layout="wide")


def secret(name, default=""):
    try:
        return st.secrets[name]
    except Exception:
        return os.environ.get(name, default)


# Optional second lock, in case the app is ever made public by mistake.
pw = secret("APP_PASSWORD")
if pw and st.session_state.get("ok") is not True:
    st.title("Transcript to Inventory")
    if st.text_input("Password", type="password") == pw:
        st.session_state["ok"] = True
        st.rerun()
    st.stop()

key = secret("GEMINI_API_KEY")
st.title("Transcript to Inventory")
with st.sidebar:
    method = st.radio("Method", ["Gemini (AI)", "Local rules (no API)"])
    job = st.radio("Job type", ["Normal", "Pearl"])
    default_model = secret("GEMINI_MODEL", "gemini-3.1-flash-lite-preview")
    models = st.session_state.get("models")
    if models:
        cur = st.session_state.get("model_pick", default_model)
        if cur not in models:
            models = [cur] + models
        model = st.selectbox("Model", models, index=models.index(cur), key="model_pick")
    else:
        model = st.text_input("Model", value=default_model)
    reorder = st.checkbox("Reorder items to the reference template (Pearl: PDF, Normal: blank report)", value=True)
    layout_label = st.radio("Layout", ["Standard", "Final report"])
    if method.startswith("Gemini") and st.button("Test key / list models"):
        if not key:
            st.session_state["model_msg"] = (False, "GEMINI_API_KEY is not set. Add it under the app's Secrets.")
        else:
            ok, msg = t.test_key(key, model.strip())
            try:
                st.session_state["models"] = t.list_models(key)
                msg += f"  {len(st.session_state['models'])} models loaded - pick one in the Model box above."
            except Exception as e:
                msg += f"  (Could not list models: {e})"
            st.session_state["model_msg"] = (ok, msg)
        st.rerun()
    if method.startswith("Gemini") and st.session_state.get("model_msg"):
        (st.success if st.session_state["model_msg"][0] else st.error)(st.session_state["model_msg"][1])

# ---- separate replacement-word lists for Normal and Pearl. Saved to a server file (survives refresh) and,
# if GITHUB_TOKEN is set in Secrets, to a private Gist (survives reboots/redeploys).
import pandas as pd
import persist


def _boot():
    g = persist.gist_read()
    if g:  # restore saved copies into the local files, then load normally
        if g.get("replacements.json"):
            t.REPL_FILE.write_text(g["replacements.json"], encoding="utf-8")
        if g.get("keywords.json"):
            t.KW_FILE.write_text(g["keywords.json"], encoding="utf-8")
    st.session_state["rules"] = t.load_rules()
    st.session_state["kws"] = t.load_keywords()


def _save_all():
    t.save_rules(st.session_state["rules"])
    t.save_keywords(st.session_state["kws"])
    persist.gist_write({"replacements.json": json.dumps(st.session_state["rules"], indent=1, ensure_ascii=False),
                        "keywords.json": json.dumps(st.session_state["kws"], indent=1, ensure_ascii=False)})
    st.session_state["ver"] = st.session_state.get("ver", 0) + 1  # fresh editors, no stale edit state


if "rules" not in st.session_state or "kws" not in st.session_state:
    _boot()
ver = st.session_state.get("ver", 0)

# ---- work-in-progress draft: survives refresh, sleep and reconnects (single-user app)
DRAFT = Path(__file__).parent / "draft.json"
_DRAFT_KEYS = ["raw", "list", "list_edit", "raw_used", "check", "job_used", "local", "review"]


def _save_draft():
    try:
        d = {k: st.session_state[k] for k in _DRAFT_KEYS if k in st.session_state}
        DRAFT.write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass


def _clear_draft():
    for k in _DRAFT_KEYS:
        st.session_state.pop(k, None)
    try:
        DRAFT.unlink()
    except OSError:
        pass


if "draft_loaded" not in st.session_state:
    st.session_state["draft_loaded"] = True
    if DRAFT.exists() and "list" not in st.session_state and not st.session_state.get("raw"):
        try:
            d = json.loads(DRAFT.read_text(encoding="utf-8"))
            for k, v in d.items():
                st.session_state[k] = tuple(v) if k == "check" else v
            if d.get("raw") or d.get("list"):
                st.session_state["draft_restored"] = True
        except Exception:
            pass
st.sidebar.button("Clear saved transcript and list", on_click=_clear_draft)

with st.sidebar.expander("Replacement words"):
    which = st.radio("Edit list for", ["Normal", "Pearl"], horizontal=True, key="rules_which").lower()
    with st.form(f"rf_{which}_{ver}"):
        df = pd.DataFrame(st.session_state["rules"][which], columns=["Find", "Replace"])
        edited = st.data_editor(df, num_rows="dynamic", width="stretch", hide_index=True, key=f"ed_{which}_{ver}")
        saved = st.form_submit_button("Save replacement words", type="primary")
    if saved:
        st.session_state["rules"][which] = [[str(a), "" if b is None or b != b else str(b)]
                                            for a, b in edited.itertuples(index=False)
                                            if a is not None and a == a and str(a).strip()]
        _save_all()
        st.session_state["flash"] = f"Saved {len(st.session_state['rules'][which])} {which} replacement words."
        st.rerun()
    if st.session_state.get("flash"):
        st.success(st.session_state.pop("flash"))
    st.caption('Whole word, ignores case. Spaces matter: " is " removes the word is. Leave Replace empty to delete a word. '
               'Press Save after editing.')
    st.download_button("Download both lists (.json)", json.dumps(st.session_state["rules"], indent=1),
                       "replacements.json", "application/json")
    up = st.file_uploader("Load lists (.json) or word_replacements.txt", type=["json", "txt"])
    if up is not None and st.session_state.get("rules_loaded") != up.file_id:
        try:
            if up.name.lower().endswith(".txt"):  # "find => replacement" lines, merged into BOTH lists
                new = t.parse_rules_txt(up.getvalue().decode("utf-8-sig", "ignore"))
                for k in ("normal", "pearl"):
                    t.merge_rules(st.session_state["rules"][k], new)
            else:
                loaded = json.loads(up.getvalue())
                for k in ("normal", "pearl"):
                    if isinstance(loaded.get(k), list):
                        st.session_state["rules"][k] = [[str(a), str(b)] for a, b in loaded[k] if str(a).strip()]
            st.session_state["rules_loaded"] = up.file_id
            _save_all()
            st.rerun()
        except Exception as e:
            st.error(f"Could not read that file: {e}")
with st.sidebar.expander("Clean / Undamaged / Working keywords"):
    kj = st.radio("Prompt", ["Normal", "Pearl"], horizontal=True, key="kw_job").lower()
    kc = st.radio("Column", ["Clean", "Undamaged", "Working"], horizontal=True, key="kw_col").lower()
    with st.form(f"kf_{kj}_{kc}_{ver}"):
        kdf = pd.DataFrame({"Keyword": st.session_state["kws"][kj][kc]})
        ked = st.data_editor(kdf, num_rows="dynamic", width="stretch", hide_index=True, key=f"kw_{kj}_{kc}_{ver}")
        ksaved = st.form_submit_button("Save keywords", type="primary")
    if ksaved:
        st.session_state["kws"][kj][kc] = [str(x).strip() for x in ked["Keyword"] if x is not None and x == x and str(x).strip()]
        _save_all()
        st.session_state["kflash"] = "Keywords saved."
        st.rerun()
    if st.session_state.get("kflash"):
        st.success(st.session_state.pop("kflash"))
    st.caption("If ANY keyword appears in a description, that column becomes N, otherwise Y. Matches letters inside text, ignoring case. Press Save after editing.")
    st.download_button("Download keywords (.json)", json.dumps(st.session_state["kws"], indent=1), "keywords.json", "application/json")
    kup = st.file_uploader("Load keywords (.json)", type="json", key="kw_up")
    if kup is not None and st.session_state.get("kw_loaded") != kup.file_id:
        try:
            loaded = json.loads(kup.getvalue())
            for j in ("normal", "pearl"):
                for c in t.KW_COLS:
                    v = loaded.get(j, {}).get(c)
                    if isinstance(v, list):
                        st.session_state["kws"][j][c] = [str(x).strip() for x in v if str(x).strip()]
            st.session_state["kw_loaded"] = kup.file_id
            _save_all()
            st.rerun()
        except Exception as e:
            st.error(f"Could not read that file: {e}")
if persist.enabled():
    gid = st.session_state.get("new_gist_id")
    if gid and not persist._secret("GIST_ID"):
        st.sidebar.warning(f"Settings gist created. Add this to Streamlit Secrets so it is reused: GIST_ID = \"{gid}\"")
    if st.session_state.get("persist_err"):
        st.sidebar.error(st.session_state["persist_err"])
    else:
        st.sidebar.caption("Settings are backed up to your private Gist.")
else:
    st.sidebar.caption("Settings are saved on the server (kept on refresh). Add GITHUB_TOKEN in Secrets to keep them across reboots.")
file_name = st.sidebar.text_input("Download file name", value="Inventory")

tf = st.file_uploader("Or load a transcript file (.txt, .docx, .xlsx, .pdf, .vtt, .srt, .csv)", type=["txt", "md", "vtt", "srt", "csv", "docx", "xlsx", "xlsm", "pdf"], key="tr_up")
if tf is not None and st.session_state.get("_tr_loaded") != (tf.name, tf.size):
    try:
        st.session_state["raw"] = t.read_transcript(tf.name, tf.getvalue())
        st.session_state["_tr_loaded"] = (tf.name, tf.size)
    except Exception as e:
        st.error(f"Could not read that file: {e}")
with st.expander("Or transcribe audio with Gemini (uses the same API key)"):
    auds = st.file_uploader("Audio file(s): mp3, wav, m4a, aac, ogg, flac, aiff, webm, mp4, amr", type=[e.lstrip(".") for e in t.AUDIO_EXTS],
                            accept_multiple_files=True, key="aud_up")
    eleven_key = secret("ELEVENLABS_API_KEY")
    engine = st.radio("Audio engine", ["Gemini", "ElevenLabs Scribe"], horizontal=True, key="aud_engine",
                      index=1 if eleven_key else 0)
    use_el = engine == "ElevenLabs Scribe"
    st.caption(("Audio is sent to ElevenLabs with ELEVENLABS_API_KEY from Secrets. " if use_el else
                "Audio is sent to Google's Gemini API with your key. Files over about 12 MB are uploaded via the Files API and deleted afterwards. ")
               + "Streamlit's default upload limit is 200 MB per file.")
    if st.button("Transcribe audio into the box below", disabled=not auds):
        if use_el and not eleven_key:
            st.error("ELEVENLABS_API_KEY is not set. Add it under the app's Secrets (Settings > Secrets), then reboot the app.")
        elif not use_el and not key:
            st.error("GEMINI_API_KEY is not set. Add it under the app's Secrets.")
        else:
            try:
                with st.spinner("Transcribing... long recordings can take a few minutes"):
                    ph = st.empty()
                    txt, warn = t.transcribe_many(key, model.strip(), [(a.name, a.getvalue()) for a in auds],
                                                  secret("GEMINI_FALLBACK_MODEL", "gemini-3.6-flash"), lambda m: ph.info(m),
                                                  engine="elevenlabs" if use_el else "gemini", eleven_key=eleven_key)
                    ph.empty()
                cur = st.session_state.get("raw", "").strip()
                st.session_state["raw"] = (cur + "\n\n" if cur else "") + txt
                st.session_state["aud_msg"] = "Audio transcribed into the Raw transcript box. Read it through, fix names and numbers, then Process." + warn
                st.rerun()
            except Exception as e:
                st.error(str(e))
    if st.session_state.get("aud_msg"):
        st.success(st.session_state.pop("aud_msg"))
with st.expander("Cost calculator (audio + processing)"):
    st.caption("Prices are USD per 1 million tokens. Pick the model for each step; prices fill in where Google publishes them. "
               "For any model marked 'enter yours', type the price from your Google AI Studio / billing page. Free tier = $0.")
    names = list(t.MODEL_PRICES)
    c1, c2 = st.columns(2)
    def _pick(col, label, default, kind):
        with col:
            st.markdown(f"**{label}**")
            m = st.selectbox("Model", names, index=names.index(default), key=f"cm_{kind}")
            a_in, t_in, o, note = t.MODEL_PRICES[m]
            st.caption(note)
            if kind == "tr":
                pa = st.number_input("Audio input $/1M", value=float(a_in or 0), step=0.05, key=f"pa_{m}")
                po = st.number_input("Text output $/1M", value=float(o or 0), step=0.05, key=f"po_{kind}_{m}")
                return pa, po
            pi = st.number_input("Text input $/1M", value=float(t_in or 0), step=0.05, key=f"pi_{m}")
            po = st.number_input("Text output $/1M", value=float(o or 0), step=0.05, key=f"po_{kind}_{m}")
            return pi, po
    p_a, p_o1 = _pick(c1, "Step 1: transcribe audio", "gemini-3.1-flash-lite", "tr")
    p_i2, p_o2 = _pick(c2, "Step 2: process transcript", "gemini-3.1-flash-lite", "pr")
    mins = st.number_input("Audio minutes per job", value=60, min_value=1, key="p_min")
    jobs = st.number_input("Jobs per month", value=40, min_value=1, key="p_jobs")
    cc = t.estimate_cost(mins, p_a, p_o1, p_i2, p_o2)
    st.write(f"Per job: transcribe **${cc['transcribe']:.3f}** + process **${cc['process']:.3f}** = **${cc['total']:.3f}**"
             f"  |  Per month ({jobs} jobs): **${cc['total'] * jobs:.2f}**")
    st.caption(f"Assumes {cc['audio_tokens']:,} audio tokens (32/sec) and about {cc['text_tokens']:,} text tokens per job. "
               "A busy model that falls back to another one is billed at the fallback's price.")
if st.session_state.pop("draft_restored", False):
    st.info("Restored your last transcript and list (the page had been refreshed or the app restarted).")
raw = st.text_area("Raw transcript", height=300, key="raw", on_change=_save_draft)

if st.button("1. Process transcript", type="primary"):
    if not raw.strip():
        st.warning("Paste a transcript first.")
    elif method.startswith("Local"):
        lst, review = t.process_local(raw, job.lower(), reorder)
        st.session_state["list"] = lst
        st.session_state["list_edit"] = lst
        st.session_state["job_used"] = job.lower()
        st.session_state["check"] = t.compare(raw, lst)
        st.session_state["raw_used"] = raw
        st.session_state["review"] = review
        st.session_state["local"] = True
    elif not key:
        st.error("GEMINI_API_KEY is not set. Add it under the app's Secrets, or switch Method to Local rules.")
    else:
        sp = prompts.NORMAL if job == "Normal" else prompts.PEARL
        sp += prompts.FIDELITY
        try:
            with st.spinner("Processing with Gemini..."):
                ph = st.empty()
                _kw = {"job": job.lower()} if "job" in inspect.signature(t.process_gemini).parameters else {}
                if not _kw:
                    st.warning("transcript_tool.py in your repo is older than app.py. Upload the new transcript_tool.py too (both files come together in the zip).")
                lst, warn, outs = t.process_gemini(key, model.strip(), sp, raw, secret("GEMINI_FALLBACK_MODEL", "gemini-3.6-flash"),
                                                   lambda m: ph.info(m), **_kw)
                ph.empty()
            st.session_state["model_out"] = outs
            if reorder:
                lst = t.reorder_for(job.lower(), lst)
            st.session_state["list"] = lst
            st.session_state["list_edit"] = lst
            st.session_state["job_used"] = job.lower()
            st.session_state["check"] = t.compare(raw, lst)
            st.session_state["raw_used"] = raw
            st.session_state["review"] = ""
            st.session_state["local"] = False
            if warn:
                st.warning(warn)
        except Exception as e:
            st.error(str(e))

_save_draft() if "list" in st.session_state else None
if "list" in st.session_state:
    st.session_state.setdefault("list_edit", st.session_state["list"])
    st.subheader("2. Formatted list (editable)")
    lst = st.text_area("List", height=400, key="list_edit", label_visibility="collapsed", on_change=_save_draft)
    om, ad, no, na = st.session_state["check"]
    po, pa, flag = t.fidelity(st.session_state.get("raw_used", ""), no, na)
    if st.session_state.get("local"):
        st.info("Local rules (no AI): nothing is invented. Words 'missing' below are mostly spoken headings that became item names, "
                "repeated item names, fillers and corrected words.")
        if st.session_state.get("review"):
            with st.expander("Things to check (corrections, go-backs, unresolved lines)", expanded=True):
                st.text(st.session_state["review"])
    elif flag:
        st.warning(f"Check this output: about {po:.1f}% of your transcript words are missing and {pa:.1f}% were added. "
                   "The model may have changed your transcript. Review the check below or try a stronger model.")
    elif st.session_state.get("raw_used") and not st.session_state.get("local"):
        st.caption(f"Looks faithful: {po:.1f}% of words missing, {pa:.1f}% added.")
    if st.session_state.get("model_out"):
        with st.expander("What the model actually returned (for troubleshooting)"):
            st.text(st.session_state["model_out"][:20000])
    with st.expander(f"Omitted / added check ({no} possibly omitted, {na} possibly added)"):
        st.write(f"**Possibly omitted** (fillers, tags and self-corrections are expected): {om or 'none'}")
        st.write(f"**Possibly added** (AU spelling and brand fixes are expected): {ad or 'none'}")

    def _tidy():
        cleaned, note = t.dedupe_list(st.session_state["list_edit"])
        st.session_state["list_edit"] = cleaned if st.session_state.get("job_used") == "pearl" else t.place_splashback(cleaned)
        st.session_state["tidy_note"] = note or "Nothing to tidy: no repeated rooms or rows found."
        _save_draft()
    st.button("Tidy list: join repeated room headings and repeated rows", on_click=_tidy,
              help="Use this if the list was built in several runs and pasted together. Splashback is also moved after Walls.")
    if st.session_state.get("tidy_note"):
        st.info(st.session_state.pop("tidy_note"))
    st.subheader("3. Export")
    _tot = len((st.session_state.get("raw_used") or "").split())
    _got = len(lst.split())
    if not st.session_state.get("local") and _tot > 50 and _got < 0.6 * _tot:
        st.error(f"The list above has only {_got} words but your transcript has {_tot}. Part of the content is missing, "
                 "so the downloads will be incomplete. Press Process again, or try another model.")
    layout = "standard" if layout_label == "Standard" else "final"
    data = t.run_macros(t.parse_list(lst), st.session_state["rules"][st.session_state.get("job_used", "normal")],
                        st.session_state["kws"][st.session_state.get("job_used", "normal")])
    base = t.safe_name(file_name)
    wb, xb = io.BytesIO(), io.BytesIO()
    t.write_word(data, layout, wb)
    t.write_excel(data, layout, xb)
    c1, c2 = st.columns(2)
    c1.download_button("Download Word", wb.getvalue(), base + ".docx",
                       "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    c2.download_button("Download Excel", xb.getvalue(), base + ".xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
