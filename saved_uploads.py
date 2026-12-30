"""Keeps a copy of the loaded report files on the server, so a page reload does not lose them.

Each browser link gets a random key (?k=... in the address). Saved files are deleted after KEEP_HOURS,
on "Clear saved files", or when the server itself restarts and wipes its temporary folder."""
from __future__ import annotations

import hashlib
import json
import re
import secrets
import shutil
import tempfile
import time
from pathlib import Path

import pandas as pd

ROOT = Path(tempfile.gettempdir()) / "service_ops_uploads"
KEEP_HOURS = 24
IST = "Asia/Kolkata"


class SavedFile:
    """Looks like a Streamlit uploaded file to the rest of the app."""

    def __init__(self, name: str, data: bytes):
        self.name, self._data, self.size = name, data, len(data)
        self.file_id = "saved-" + hashlib.sha256(data).hexdigest()[:16]

    def getvalue(self) -> bytes:
        return self._data


def _digest(files) -> str:
    """Same fingerprint as app.py makes, so the original upload time can be put back."""
    digest = hashlib.sha256()
    for f in files:
        digest.update(f.name.encode("utf-8", errors="replace"))
        digest.update(hashlib.sha256(f.getvalue()).digest())
    return digest.hexdigest()


def _folder(key):
    return ROOT / key if key and re.fullmatch(r"[A-Za-z0-9_-]{20,40}", key) else None


def _remove_old() -> None:
    for d in ROOT.glob("*"):
        try:
            if time.time() - (d / "files.json").stat().st_mtime > KEEP_HOURS * 3600:
                shutil.rmtree(d, ignore_errors=True)
        except OSError:
            pass


def keep_uploads(st, uploaded):
    """Save new uploads; when nothing is uploaded (after a reload), return the saved files."""
    try:
        _remove_old()
        key = st.query_params.get("k")
        folder = _folder(key)
        if uploaded:
            if folder is None:
                key = secrets.token_urlsafe(18)
                st.query_params["k"] = key
                folder = _folder(key)
            mark = _digest(uploaded)
            manifest = folder / "files.json"
            old = json.loads(manifest.read_text()) if manifest.exists() else {}
            if old.get("mark") != mark:
                shutil.rmtree(folder, ignore_errors=True)
                folder.mkdir(parents=True, mode=0o700)
                for i, f in enumerate(uploaded):
                    (folder / str(i)).write_bytes(f.getvalue())
                manifest.write_text(json.dumps({"mark": mark, "names": [f.name for f in uploaded],
                                                "at": pd.Timestamp.now(tz=IST).isoformat()}))
            files = uploaded
        else:
            if folder is None or not (folder / "files.json").exists():
                return uploaded
            old = json.loads((folder / "files.json").read_text())
            files = [SavedFile(n, (folder / str(i)).read_bytes()) for i, n in enumerate(old["names"])]
            st.session_state.setdefault("_upload_times", {}).setdefault(old["mark"], pd.Timestamp(old["at"]))
            st.info(f"Showing the saved files uploaded on {pd.Timestamp(old['at']):%d %b %Y, %I:%M %p}: "
                    + ", ".join(old["names"]))
        if st.button("Clear saved files", key="clear_saved_uploads"):
            shutil.rmtree(folder, ignore_errors=True)
            st.session_state["_uploader_round"] = st.session_state.get("_uploader_round", 0) + 1
            st.rerun()
        return files
    except OSError as exc:                       # saving is a convenience: never block the app
        st.caption(f"Files could not be saved for reload ({exc}).")
        return uploaded
