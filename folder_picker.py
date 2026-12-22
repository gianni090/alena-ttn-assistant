"""One session-local folder. The browser sends bytes only on explicit request."""
from __future__ import annotations

import base64
import binascii
import json
from pathlib import Path
import uuid

import streamlit as st
from catalog import MAX_FILE_BYTES, from_manifest, verify_manifest_upload

PICKER_RELEASE = "0.16.2"

picker = st.components.v2.component(
    "ttn_folder_picker_v2",
    html='<div class="folder"><input type="file" webkitdirectory multiple hidden><button type="button">Выбрать папку с ТТН</button><output aria-live="polite"></output></div>',
    css="""
    .folder {display:flex;align-items:center;gap:12px;flex-wrap:wrap;font-family:inherit}
    button{font:inherit;font-weight:600;cursor:pointer;background:#28694f;color:white;
      border:1px solid #388462;border-radius:10px;padding:10px 19px;min-height:44px}
    button:hover{background:#20573f} button:focus-visible{outline:3px solid #77b495;outline-offset:2px}
    output{font-size:.9rem;color:inherit} output:empty{display:none}
    """,
    js=Path(__file__).with_name("folder_picker.js").read_text(encoding="utf-8"),
)


def make_request(entry, generation):
    return dict(id=uuid.uuid4().hex, generation=generation, path=entry.path)


def receive_book(event, request, entry):
    if not request or not all(event.get(k)==request[k] for k in ("id","generation","path")) or entry.path!=request["path"]:
        raise ValueError("Выбор изменился. Откройте нужный файл ещё раз.")
    if event.get("error"):
        raise ValueError("Не удалось прочитать файл. Проверьте доступ к сети и выберите папку заново.")
    encoded = event.get("content")
    if not isinstance(encoded,str) or len(encoded)>4*((MAX_FILE_BYTES+2)//3):
        raise ValueError("Не удалось загрузить Excel до 16 МБ.")
    try:
        data=base64.b64decode(encoded,validate=True)
    except (ValueError,binascii.Error) as exc:
        raise ValueError("Передача прервалась. Откройте Excel повторно.") from exc
    try:
        verify_manifest_upload(entry,entry.name,data)
    except ValueError as exc:
        raise ValueError("Размер файла изменился. Обновите папку и снова откройте бланк.") from exc
    return data


def cache_book(books, key, data, active=None):
    """Keep the workbook being filled while comparing other search results."""
    books[key] = data
    while len(books) > 3:
        oldest = next(k for k in books if k not in (key, active))
        books.pop(oldest)


def clear_folder():
    for k in ("folder_index","folder_links","folder_request","folder_books","folder_error","folder_preview","folder_active"):
        st.session_state.pop(k,None)


def select_folder():
    state=st.session_state
    previous=state.get("folder_index")
    pending=state.get("folder_request")
    result=picker(key="ttn_live_folder",data={
        "generation":previous[0] if previous else None,
        "request":pending, "error":bool(state.get("folder_error"))
    }, on_event_change=lambda:None)
    event=result.event
    if isinstance(event,dict) and event.get("kind")=="folder":
        clear_folder()
        try:
            token=uuid.UUID(event["generation"]).hex
            raw=json.dumps(dict(schema="alena-ttn-catalog-v1",files=event["files"]),ensure_ascii=False,separators=(",",":")).encode()
            entries=from_manifest(raw)
            state.folder_links=max(0,int(event.get("links",0)))
            state.folder_index=(str(uuid.UUID(token)),entries,int(event.get("skipped",0)))
        except (ValueError,TypeError,KeyError,AttributeError) as exc:
            state.folder_error=f"Не удалось прочитать список. Выберите папку повторно. {exc}"
        st.rerun()
    if isinstance(event,dict) and event.get("kind")=="book" and pending and event.get("id")==pending["id"]:
        state.pop("folder_request",None)
        try:
            entry=next(e for e in previous[1] if e.path==pending["path"])
            data=receive_book(event,pending,entry)
            books=state.setdefault("folder_books",{})
            cache_book(books,entry.id,data,state.get("folder_active"))
            state.folder_preview=entry.id
        except (ValueError,StopIteration) as exc:
            state.folder_error=str(exc) or "Файл больше не найден. Обновите папку."
        st.rerun()
    if state.get("folder_error"):
        st.warning(state.folder_error)
    if pending:
        st.caption("Загружаю выбранный бланк…")
        if st.button("Отменить открытие"):
            state.pop("folder_request",None)
            st.rerun()
    if previous:
        _,entries,skipped=previous
        if state.get("folder_links"):
            st.warning(f"В поиск не попали ярлыки Windows ({state.folder_links}). Чтобы добавить их, откройте «Помощник Windows» ниже и подготовьте папку с копиями.")
        if skipped:
            st.warning(f"Пропущено файлов с нулевым размером, размером более 16 МБ или слишком длинным путём — {skipped}.")
        return entries
    return []


def open_book(entry):
    state=st.session_state
    loaded=state.get("folder_books",{}).get(entry.id)
    if loaded is None:
        if st.button("Открыть бланк",type="primary",key="read_"+entry.id,disabled=bool(state.get("folder_request"))):
            state.pop("folder_error",None)
            state.folder_request=make_request(entry,state.folder_index[0])
            st.rerun()
    return loaded
