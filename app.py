from __future__ import annotations

import hashlib
import json
import os
from pathlib import Path

import streamlit as st

from access import is_configured, verify_password, access_version
from ai import PROVIDERS, extract
from benchmark import run_benchmark, CASES
from ttn import generate, inspect_template, rank_templates, validate

st.set_page_config(page_title="ТТН | Алёна", page_icon="📄", layout="wide")
st.markdown("""
<style>
.block-container {max-width: 1160px; padding-top: 2rem; padding-bottom: 3rem;}
h1,h2,h3 {letter-spacing: -.025em;}
[data-testid="stFileUploaderDropzone"] {border: 1px dashed #9ca3af; border-radius: 12px;}
[data-testid="stSidebar"] {border-right: 1px solid #e4e9e9;}
[data-testid="stMetric"] {background: #f3f7f6; padding: 14px; border-radius: 10px;}
</style>
""", unsafe_allow_html=True)

def get_secret(name: str) -> str:
    if os.getenv(name):
        return os.environ[name]
    try:
        return str(st.secrets.get(name, ""))
    except Exception:
        return ""

# Access must be checked before file uploads, model selection or API calls.
# This is a shared-password pilot gate, not a replacement for corporate SSO.
access_password = get_secret("APP_ACCESS_PASSWORD")
if not is_configured(access_password):
    st.title("Рабочий помощник Алёны")
    st.warning("Приложение закрыто. Администратор должен задать APP_ACCESS_PASSWORD в Secrets (не менее 12 символов).")
    st.stop()

access_id = access_version(access_password)
if st.session_state.get("access_verified") != access_id:
    st.title("Рабочий помощник Алёны")
    st.caption("Вход в рабочее пространство подготовки ТТН")
    with st.form("login", clear_on_submit=True):
        entered = st.text_input("Пароль доступа", type="password")
        submit = st.form_submit_button("Войти", type="primary")
    if submit:
        if verify_password(entered, access_password):
            st.session_state["access_verified"] = access_id
            st.rerun()
        else:
            st.error("Неверный пароль.")
    st.stop()

with st.sidebar:
    if st.button("Выйти из приложения"):
        for key in list(st.session_state.keys()):
            del st.session_state[key]
        st.rerun()
    st.header("Настройки ИИ")
    provider = st.selectbox("Режим", ["Без ИИ"] + list(PROVIDERS))
    if provider != "Без ИИ":
        secret_name = "OPENROUTER_API_KEY" if provider.startswith("OpenRouter") else "GROQ_API_KEY"
        configured = get_secret(secret_name)
        if configured:
            st.success("API-ключ настроен администратором")
            api_key = configured
        else:
            api_key = st.text_input("API-ключ", type="password",
                                    help="Ключ нужен только для текущего сеанса. Для постоянной работы задайте его в Secrets.")
        st.caption("Выбрана бесплатная модель: " + PROVIDERS[provider][1])
        st.caption("Без автоматического платного переключения.")
    else:
        api_key = ""
        st.caption("Поиск, заполнение и скачивание работают без API-ключа.")
    st.divider()
    st.caption("Рабочие шаблоны загружаются в текущий сеанс; приложение не сохраняет их в GitHub.")
    st.caption("Пилотная версия · ТТН СП-31")

st.title("Подготовка ТТН")
st.caption("Выберите шаблон, перенесите данные из заявки и проверьте готовую копию.")

with st.expander("Проверка качества ИИ на учебных примерах"):
    st.caption("Три сценария на полностью вымышленных данных: полная заявка, пропущенные реквизиты и противоречия. Не отправляет рабочие Excel или введённые данные.")
    if provider == "Без ИИ" or not api_key:
        st.info("Выберите модель в настройках и подключите API-ключ.")
    elif st.button("Проверить выбранную модель (до 3 запросов)"):
        with st.spinner("Тестируем модель на вымышленных задачах…"):
            rows = run_benchmark(provider, api_key)
        st.session_state.setdefault("benchmarks", {})[provider] = rows
    results = st.session_state.get("benchmarks", {})
    if results:
        summary = []
        for name, rows in results.items():
            complete = len(rows) == len(CASES) and all(r["Статус"] == "OK" for r in rows)
            summary.append({"Модель": name, "Тест": "Завершён" if complete else "Не завершён",
                            "Верно": sum(r["Верно"] for r in rows),
                            "Необходимые данные": sum(r["Нужно"] for r in rows),
                            "Ошибочные поля": sum(r["Ошибочно"] for r in rows),
                            "Пропуски": sum(r["Пропущено"] for r in rows),
                            "Время, с": round(sum(r["Секунды"] for r in rows), 1)})
        st.dataframe(summary, hide_index=True, use_container_width=True)
        for name, rows in results.items():
            st.caption(name)
            st.dataframe(rows, hide_index=True, use_container_width=True)
        st.caption("Выбирайте модели без ложных реквизитов; сравнивайте точность и время только при завершённых тестах.")

st.subheader("1. Подберите шаблон")
uploads = st.file_uploader("Загрузите Excel из рабочей папки", type=["xls","xlsx"],
                           accept_multiple_files=True,
                           help="Можно выделить несколько файлов. Приложение ищет среди них по названию и содержимому.")
if not uploads:
    st.info("Добавьте один или несколько доверенных ранее заполненных бланков ТТН. Например, варианты «ПРОВОЗ» и «декл СВС».")
    st.stop()

templates = []
for upload in uploads:
    try:
        templates.append(inspect_template(upload.name, upload.getvalue()))
    except Exception as e:
        st.warning(f"Не удалось прочитать {upload.name}: {e}")
if not templates:
    st.error("Нет читаемых шаблонов.")
    st.stop()

query = st.text_input("Найти по получателю, маршруту или типу", placeholder="Например: РКХП, Деметра, ПРОВОЗ")
ranked = rank_templates(templates, query)
display_names = [f"{t.name} · {t.variant} · {len(t.fields)} полей" for t,_ in ranked]
selected = st.selectbox("Выберите нужный документ", range(len(ranked)),
                        format_func=lambda i: display_names[i],
                        key=f"pick_{hashlib.sha256(query.encode()).hexdigest()[:8]}_{'_'.join(t.id for t,_ in ranked)}")
template, score = ranked[selected]
if query and ranked[0][1] == 0:
    st.warning("Совпадений по запросу нет. Проверьте шаблон вручную.")
elif query and len(ranked)>1 and ranked[0][1] == ranked[1][1]:
    st.info("Есть несколько одинаково подходящих документов. Выберите нужный вручную.")
for warning in template.warnings:
    st.warning(warning)
if not template.fields:
    st.stop()
st.success(f"Выбран шаблон: {template.variant}. Найдено {len(template.fields)} групп изменяемых полей.")

prefix = template.id
def new_document():
    for key in list(st.session_state.keys()):
        if prefix in key and key.startswith(("value_", "keep_", "crm_", "onec_", "manager_", "candidates_", "confirmed_")):
            del st.session_state[key]
    st.session_state.pop("generated", None)

st.button("Очистить поля для новой ТТН", on_click=new_document)
st.subheader("2. Источники данных")
with st.expander("Вставить данные заявки, партнёра или менеджера", expanded=provider!="Без ИИ"):
    c1,c2 = st.columns(2)
    with c1:
        crm = st.text_area("Битрикс24 — заявка / карточка партнёра", height=130, key=f"crm_{prefix}")
        onec = st.text_area("1С — дополнительные данные", height=110, key=f"onec_{prefix}")
    with c2:
        manager = st.text_area("Указания менеджера (текст / расшифровка)", height=130, key=f"manager_{prefix}")
        st.caption("Вставляйте только сведения, относящиеся к текущей ТТН. Номер заявки 1С не равен номеру ТТН; организация, заказчик и грузоотправитель — отдельные роли.")
    sources = {"Битрикс": crm, "1С": onec, "Менеджер": manager}
    if provider != "Без ИИ":
        st.caption("Кнопка «Извлечь данные с ИИ» отправляет введённый текст выбранному провайдеру. Excel и старые значения шаблона не отправляются.")
        if st.button("Извлечь данные с ИИ", type="primary", disabled=not (api_key and any(sources.values()))):
            try:
                with st.spinner("Извлекаю только найденные значения…"):
                    candidates = extract(provider, api_key, {f.key:f.label for f in template.fields}, sources)
                st.session_state[f"candidates_{prefix}"] = candidates
                for field in template.fields:
                    idx = f"value_{prefix}_{field.key}"
                    if field.key in candidates and not st.session_state.get(idx) and not st.session_state.get(f"keep_{prefix}_{field.key}"):
                        st.session_state[idx] = candidates[field.key]["value"]
                st.success(f"Найдено {len(candidates)} полей. Сверьте предложенные значения ниже.")
            except Exception as e:
                st.error(str(e))
    else:
        st.caption("Можно скопировать сведения в поля вручную. ИИ необязателен.")
st.subheader("3. Изменяемые поля")
st.caption("Подтвердите каждое новое значение. Данные прежнего рейса не копируются автоматически.")

values = {}
keep = set()
candidates = st.session_state.get(f"candidates_{prefix}", {})
for f in template.fields:
    with st.container(border=True):
        a,b = st.columns([3,1])
        with a:
            key = f"value_{prefix}_{f.key}"
            if f.key == "organization" or f.key == "sender" or f.key == "loading_address":
                value = st.text_area(f.label, key=key, height=85)
            else:
                value = st.text_input(f.label, key=key)
            values[f.key] = value
            if f.key in candidates:
                data = candidates[f.key]
                st.caption(f"ИИ: {data['source']} · «{data['evidence'][:200]}» — проверьте.")
        with b:
            if st.checkbox("Оставить исходное", key=f"keep_{prefix}_{f.key}"):
                keep.add(f.key)
        with st.expander("Исходное значение и ячейки"):
            for t in f.targets:
                st.write(f"{t.sheet}!{t.address}: {t.original or '— пусто —'}")

st.subheader("4. Проверка и скачивание")
errors = validate(template.fields, values, keep)
st.progress((len(template.fields)-sum(1 for f in template.fields if f.key not in keep and not values.get(f.key, '').strip()))/len(template.fields),
            text="Заполнение отмеченных полей")
if errors:
    for error in errors:
        st.warning(error)
else:
    st.success("Все отмеченные поля заполнены или подтверждены.")
st.caption("Неотмеченные ячейки, включая намеренно пустые данные водителя, не изменяются. В пилоте скачивание формирует .xlsx.")
fingerprint = hashlib.sha256(json.dumps([prefix, values, sorted(keep)], ensure_ascii=False, sort_keys=True).encode()).hexdigest()
confirmed = st.checkbox("Проверила маршрут, реквизиты, новые значения и исходные поля, оставленные без изменений.",
                        key=f"confirmed_{prefix}_{fingerprint}")
if st.button("Сформировать ТТН", type="primary", disabled=bool(errors) or not confirmed):
    try:
        with st.spinner("Создаю копию и проверяю записанные ячейки…"):
            result, changes = generate(template, values, keep)
        st.session_state["generated"] = (fingerprint, result, changes)
        st.success("Копия подготовлена. Перед передачей проверьте печатный вид в Excel.")
    except Exception as e:
        st.error(str(e))
generated = st.session_state.get("generated")
if generated and generated[0] == fingerprint and confirmed:
    if generated[2]:
        st.dataframe(generated[2], use_container_width=True, hide_index=True)
    else:
        st.caption("Все отмеченные значения были оставлены исходными.")
    st.download_button("Скачать ТТН (.xlsx)", generated[1],
                       file_name=f"{Path(template.name).stem}_ТТН.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       type="primary")
