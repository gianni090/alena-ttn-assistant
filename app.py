from __future__ import annotations

import hashlib
import json
import os
from pathlib import Path

import streamlit as st

from access import is_configured, verify_password, access_version
# Streamlit can retain imported modules from the previous GitHub release.
# Verify the catalog API before importing its names and dependent benchmarks.
st.set_page_config(page_title="ТТН | Алёна", page_icon="📄", layout="wide")
try:
    import importlib
    import ttn
    import ai
    # Hot deployments must not use a previous color-only field parser.
    for module, attribute, release in ((ttn,"FIELD_MAP_RELEASE","0.16.1"),(ai,"FIELD_RULES_RELEASE","0.16")):
        if getattr(module,attribute,None)!=release:
            importlib.invalidate_caches()
            importlib.reload(module)
        if getattr(module,attribute,None)!=release:
            raise ImportError("Обновление распознавания полей ещё не завершено.")
    from ai import PROVIDERS, extract, check_connection
    from ttn import generate, inspect_template, validate, format_field_value, manual_candidates, add_manual_fields, MANUAL_ROLES
    from catalog_runtime import RELEASE, ensure_catalog_current
    refreshed_catalog = ensure_catalog_current()
    from catalog import collect, from_zip, from_manifest, verify_manifest_upload, search, content_text, auto_choice, route_query, Hit, SearchIndex, interpret, is_simulated_workbook
    from demo_catalog import demo_workbook
    import folder_picker
    if getattr(folder_picker, "PICKER_RELEASE", None) != "0.16.2":
        importlib.invalidate_caches()
        importlib.reload(folder_picker)
    from folder_picker import select_folder, open_book, clear_folder
    from preview import render_preview, MAX_PAGES
except ImportError:
    import logging
    logging.exception("TTN catalog startup failed")
    st.error("Обновление приложения ещё не завершено. Обновите страницу через минуту. Если сообщение остаётся, администратору нужно перезапустить приложение: Manage app → ⋮ → Reboot app.")
    st.stop()

# Old class instances and indexes are incompatible with refreshed modules.
# Preserve authentication and user settings, but rebuild catalog state.
if refreshed_catalog or st.session_state.get("catalog_runtime_release") != RELEASE:
    for key in ("zip_catalog", "manifest_catalog", "content_index", "compiled_search",
                "active_catalog_id", "workbook_preview", "active_preparation", "generated"):
        st.session_state.pop(key, None)
    st.session_state["catalog_runtime_release"] = RELEASE

st.markdown("""
<style>
.block-container {max-width: 1180px; padding-top: 1.4rem; padding-bottom: 3rem;}
h1,h2,h3 {letter-spacing: -.025em;}
.st-key-workspace_header, .st-key-login_card {
    background: color-mix(in srgb, currentColor 4%, transparent);
    border-radius: 0.9rem;
}
.st-key-workspace_header {border-left: 4px solid #6A9E7C;}
.st-key-workspace_header h1 {margin-bottom: 0; padding-bottom: 0.1rem;}
.st-key-login_card {max-width: 540px; margin: min(8vh, 4.5rem) auto 0;}
.st-key-login_card h1 {font-size: 1.85rem;}
[data-testid="stFileUploaderDropzone"] {
    border: 1px dashed color-mix(in srgb, currentColor 30%, transparent);
    border-radius: 0.75rem;
}
[data-testid="stMetric"] {padding: 0.8rem 1rem;}
[data-testid="stMetricValue"] {font-variant-numeric: tabular-nums;}
[data-testid="stCaptionContainer"] {line-height: 1.48;}
[data-testid="stSidebar"] h2 {font-size: 1.08rem;}
@media (max-width: 650px) {
    .block-container {padding: 1rem 1rem 2rem;}
    .st-key-login_card {margin: 1rem auto 0;}
}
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
    with st.container(border=True, key="login_card"):
        st.title("Рабочий помощник Алёны")
        st.caption("Вход в рабочее пространство подготовки ТТН · каталог 0.16.2")
        with st.form("login", clear_on_submit=True, border=False):
            entered = st.text_input("Пароль доступа", type="password")
            submit = st.form_submit_button("Войти", type="primary", width="stretch")
        if submit:
            if verify_password(entered, access_password):
                st.session_state["access_verified"] = access_id
                st.rerun()
            else:
                st.error("Неверный пароль.")
        st.caption("Оформление: меню ⋮ вверху справа → Light / Dark / System.")
    st.stop()

with st.sidebar:
    st.markdown("## ТТН-помощник")
    st.caption("Рабочий каталог Алёны · 0.16.2")
    st.divider()
    with st.expander("Настройки ИИ"):
        provider = st.selectbox("Режим", ["Без ИИ"] + list(PROVIDERS))
        if provider != "Без ИИ":
            secret_name = "OPENROUTER_API_KEY" if provider.startswith("OpenRouter") else "GROQ_API_KEY"
            configured = get_secret(secret_name)
            override_key = bool(configured) and st.checkbox("Использовать другой ключ в этом сеансе", key=f"override_{secret_name}")
            if configured and not override_key:
                st.success("API-ключ настроен администратором")
                api_key = configured
            else:
                api_key = st.text_input("API-ключ", type="password", key=f"api_{secret_name}",
                                        help="Вставьте ключ выбранного провайдера без кавычек и слова Bearer. Для постоянной работы задайте его в Secrets.")
            st.caption("Выбрана бесплатная модель: " + PROVIDERS[provider][1])
            if provider.startswith("Groq"):
                st.caption("Подключение: официальный клиент Groq.")
            st.caption("Без автоматического платного переключения.")
            if st.button("Проверить API-ключ", disabled=not api_key.strip(), width="stretch"):
                with st.spinner("Проверяем подключение…"):
                    ok, message = check_connection(provider, api_key)
                if ok:
                    st.success(message)
                else:
                    st.error(message)
            st.caption("Проверка ключа не отправляет документы и не запускает генерацию текста.")
        else:
            api_key = ""
            st.caption("Поиск, заполнение и скачивание работают без API-ключа.")
    with st.expander("Дополнительные настройки"):
        testing = st.toggle("Тестирование",key="test_mode")
        feedback = st.toggle("Оценивать результаты поиска",key="feedback_mode")
        alternate = st.selectbox("Способ загрузки",["Выбрать папку","Отдельные Excel","ZIP с вложенными папками","Рабочая папка целиком","Сетевая папка — каталог (JSON)"],disabled=testing)
        st.caption("Смена способа загрузки или переход к тестированию закроет текущую папку. Тему можно сменить в меню ⋮ вверху справа.")
    st.caption("Файлы хранятся в текущем сеансе и не сохраняются в GitHub.")
    if st.button("Выйти из приложения", width="stretch"):
        for key in list(st.session_state.keys()):
            del st.session_state[key]
        st.rerun()

with st.container(border=True, key="workspace_header"):
    st.title("Подготовка ТТН")
    st.caption("Поиск по сообщению менеджера и заполнение копии Excel")

if testing:
    from benchmark import run_benchmark, CASES
    from search_benchmark import run_search_benchmark, metrics as search_metrics
    from demo_catalog import demo_entries, demo_zip
    from large_catalog import large_entries, large_groups, large_part_zip, N_FOLDERS
    from scale_benchmark import run_scale_benchmark, scale_metrics
    from stress_benchmark import run_stress_benchmark, metrics as stress_metrics, summary as stress_summary
    st.warning("Режим тестирования. Для рабочих документов отключите его в боковом меню.")
    with st.expander("Проверка качества ИИ"):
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
            st.dataframe(summary, hide_index=True, width="stretch")
            for name, rows in results.items():
                st.caption(name)
                st.dataframe(rows, hide_index=True, width="stretch")
            st.caption("Выбирайте модели без ложных реквизитов; сравнивайте точность и время только при завершённых тестах.")

    with st.expander("Проверить точность поиска (60 сценариев)"):
        st.caption("Проверка правил на 224 смоделированных Excel: обычная речь, опечатки, типы, отсутствие файла и противоречия. Цель для реальной работы — 96%. Результат симуляции не доказывает точность на рабочей папке.")
        if st.button("Запустить тест поиска", key="run_search_quality"):
            with st.spinner("Проверяем подбор без ИИ…"):
                st.session_state["search_quality_v2"] = run_search_benchmark()
        if "search_quality_v2" in st.session_state:
            quality_rows=st.session_state["search_quality_v2"]
            m=search_metrics(quality_rows)
            c1,c2,c3=st.columns(3)
            c1.metric("Верные решения",f"{m['correct']}/{m['total']}")
            c2.metric("Правильный автоподбор",f"{m['positive_correct']}/{m['positive']}")
            c3.metric("Безопасное уточнение",f"{m['safe']}/{m['negative']}")
            st.progress(m["correct"]/m["total"],text=f"Точность на симуляции: {100*m['correct']/m['total']:.1f}%")
            st.caption(f"Top-1: {m['top1']}/{m['positive']} · Top-5: {m['top5']}/{m['positive']} (однозначные задания).")
            st.dataframe(quality_rows,hide_index=True,width="stretch")

    with st.expander("Нагрузочный тест поиска (100 сценариев, 10 000 Excel)"):
        st.caption("Проверяет автоматический выбор маршрута и типа, похожие филиалы, опечатки, неоднозначные и отсутствующие шаблоны. Без ИИ API. Фиксированный набор синтетических сценариев, не независимая оценка на реальных данных.")
        if st.button("Проверить поиск на 10 000 Excel", key="run_scale_quality"):
            with st.spinner("Строим индекс и проверяем 100 запросов…"):
                st.session_state["scale_quality_v1"] = run_scale_benchmark()
        if "scale_quality_v1" in st.session_state:
            scale_rows,build_ms=st.session_state["scale_quality_v1"]
            m=scale_metrics(scale_rows)
            c1,c2,c3=st.columns(3)
            c1.metric("Верные решения",f"{m['correct']}/{m['total']}")
            c2.metric("Правильный автоподбор",f"{m['positive_correct']}/{m['positive']}")
            c3.metric("Ошибочные автовыборы",m["unsafe"])
            st.progress(m["correct"]/m["total"],text=f"Точность решений: {100*m['correct']/m['total']:.1f}%")
            st.caption(f"Top-1: {m['top1']}/{m['positive']} · Top-5: {m['top5']}/{m['positive']} · правильные уточнения: {m['safe']}/{m['negative']}. Построение индекса: {build_ms/1000:.2f} с; поиск и автовыбор p50: {m['p50_ms']:.2f} мс, p95: {m['p95_ms']:.2f} мс (без загрузки Excel и интерфейса).")
            st.dataframe(scale_rows,hide_index=True,width="stretch",height=420)
            st.download_button("Скачать результаты теста (JSON)",json.dumps(scale_rows,ensure_ascii=False,indent=2),file_name="scale_search_100.json",mime="application/json",on_click="ignore")

    with st.expander("Расширенная валидация поиска (3 000 сценариев)"):
        st.caption("12 групп по 250 запросов; 1 968 для доработки правил, 1 032 — контрольные, с другими семействами контрагентов и формулировками. Фиксированный синтетический набор, не независимая рабочая выборка. Без API.")
        if st.button("Запустить 3 000 проверок",key="run_stress"):
            prog=st.progress(0,text="Строим индекс…")
            rows,build,dataset=run_stress_benchmark(progress=lambda i,n:prog.progress(i/n,text=f"Проверено {i} из {n}"))
            prog.empty()
            st.session_state["stress_v1"]=(rows,build,dataset)
        if "stress_v1" in st.session_state:
            rows,build,dataset=st.session_state["stress_v1"]
            m=stress_metrics(rows)
            hold=stress_metrics([r for r in rows if r["Выборка"]=="Контроль"])
            c1,c2,c3=st.columns(3)
            c1.metric("Верные решения",f"{m['correct']}/{m['total']}")
            c2.metric("Контроль: верные решения",f"{hold['correct']}/{hold['total']}")
            c3.metric("Ошибочные автовыборы",m["unsafe"])
            st.caption(f"Контроль: Top-1 {hold['top1']}/{hold['positive']}; правильный автоподбор {hold['positive_correct']}/{hold['positive']}; правильные уточнения {hold['safe']}/{hold['negative']}. p95 всего набора {m['p95_ms']:.2f} мс без открытия Excel.")
            def readable(summary,key):
                return [{key:r[key],"Запросов":r["total"],"Верно":r["correct"],"Точность решений":f"{100*r['correct']/r['total']:.1f}%","Верный автоподбор":f"{r['positive_correct']}/{r['positive']}","Ложный автовыбор":r["unsafe"],"Top-1":f"{r['top1']}/{r['positive']}"} for r in summary]
            st.dataframe(readable(stress_summary(rows,"Выборка"),"Выборка"),hide_index=True,width="stretch")
            part=st.radio("Разбивка ошибок",["Все 3 000","Только контроль"],horizontal=True,key="stress_part")
            shown=rows if part=="Все 3 000" else [r for r in rows if r["Выборка"]=="Контроль"]
            st.dataframe(readable(stress_summary(shown,"Сценарий"),"Сценарий"),hide_index=True,width="stretch")
            errors=[r for r in shown if not r["Верно"]]
            st.caption(f"Ошибочных или требующих лишнего уточнения запросов: {len(errors)}.")
            if errors:
                st.dataframe(errors,hide_index=True,width="stretch",height=320)
            st.download_button("Скачать все 3 000 результатов (JSON)",json.dumps({"dataset":dataset,"build_ms":build,"rows":rows},ensure_ascii=False,indent=2),file_name="stress_search_3000.json",mime="application/json",on_click="ignore")
            st.caption(f"Идентификатор набора: {dataset}. Точность на реальной папке измеряется отдельно.")

def search_review(catalog_id, query, hits, choice, is_training):
    """Explicit, session-local labels. No automatic retraining, no file contents."""
    if not feedback or not query.strip():
        return
    review_id=hashlib.sha256(json.dumps([catalog_id,query],ensure_ascii=False).encode()).hexdigest()[:16]
    first=choice or (hits[0] if hits else None)
    with st.expander("Оценить качество этого поиска"):
        st.caption("Необязательно. Подтверждения помогают измерить точность на реальной папке. Оценка не меняет правила автоматически.")
        options=["Лучший предложенный подходит"] if first else ["Правильно: файлов нет"]
        if len(hits)>1:
            options.append("Подходит другой найденный")
        options.extend(["Нужный файл не найден","Правильно запросить уточнение"])
        label=st.radio("Как сработал поиск?",options,index=None,key=f"review_{review_id}")
        mark_simulation=st.checkbox("Запрос на симуляции",value=is_training,disabled=is_training,key=f"simulation_review_{review_id}")
        correct_path=""
        if label=="Подходит другой найденный":
            second=st.selectbox("Какой именно?",[h.entry.path for h in hits if h.entry.id!=first.entry.id],index=None,key=f"review_path_{review_id}",placeholder="Укажите верный вариант")
            correct_path=second or ""
        elif label=="Нужный файл не найден":
            correct_path=st.text_input("Название или путь верного файла (если известно)",key=f"review_expected_{review_id}",max_chars=500)
        elif label=="Лучший предложенный подходит":
            correct_path=first.entry.path
        if st.button("Сохранить оценку",disabled=not label or (label=="Подходит другой найденный" and not correct_path),key=f"save_review_{review_id}"):
            journal=st.session_state.setdefault("search_reviews",{})
            simulated=mark_simulation or is_training or bool(first and first.entry.simulation_marked)
            if first and not simulated:
                try:
                    simulated=is_simulated_workbook(first.entry.read_data())
                except Exception:
                    pass
            journal[review_id]={"Запрос":query,"Предложен":first.entry.path if first else "","Автовыбор":bool(choice),"Оценка":label,"Верный путь":correct_path,"Симуляция":simulated}
            if len(journal)>500:
                journal.pop(next(iter(journal)))
        journal=st.session_state.get("search_reviews",{})
        if review_id in journal:
            st.success("Оценка сохранена в текущем сеансе.")
        if journal:
            real=[r for r in journal.values() if not r.get("Симуляция",r.get("Учебный",False))]
            measured=[r for r in real if r["Оценка"] in ("Лучший предложенный подходит","Подходит другой найденный","Нужный файл не найден")]
            if measured:
                n=sum(r["Оценка"]=="Лучший предложенный подходит" for r in measured)
                st.caption(f"Top-1 по оценённым рабочим запросам с ожидаемым файлом: {n} из {len(measured)} ({100*n/len(measured):.1f}%). Не случайная выборка.")
            st.download_button("Скачать оценки поиска (JSON)",json.dumps(list(journal.values()),ensure_ascii=False,indent=2),file_name="search_feedback.json",mime="application/json",key=f"download_reviews_{review_id}",on_click="ignore")
            st.caption("Оценки остаются в текущем сеансе. Скачайте их для последующего анализа.")
    
LARGE_SOURCE = "Большая симуляция (10 000 Excel)"
COMPACT_SOURCE = "Компактная симуляция (224 Excel)"
NETWORK_SOURCE = "Сетевая папка — каталог (JSON)"
DIRECT_SOURCE = "Выбрать папку"
st.subheader("1. Подбор шаблона")
with st.container(border=True, key="catalog_source_panel"):
    source = st.radio("Источник шаблонов", [LARGE_SOURCE,COMPACT_SOURCE], horizontal=True) if testing else alternate
    if source != DIRECT_SOURCE:
        clear_folder()
    if source == DIRECT_SOURCE:
        st.markdown("**Рабочая папка**")
        if not st.session_state.get("folder_index"):
            st.write("Выберите «Общие ТТН» целиком. Вложенные папки попадут в поиск автоматически.")
            st.caption("Браузер передаст сайту названия, относительные пути и размеры файлов. Содержимое одного Excel передаётся только по кнопке «Открыть бланк». Оригинал остаётся в папке.")
        entries = select_folder()
        with st.expander("Помощник Windows 1.1 для ярлыков (.lnk)", expanded=bool(st.session_state.get("folder_links"))):
            st.write("Если в Проводнике указан тип «Ярлык», проверьте, открывается ли через него таблица на этом компьютере. Если Windows не находит исходник, попросите прислать сам Excel или подключите рабочую папку.")
            try:
                package = Path(__file__).resolve().parent / "windows-helper" / "TTN_Windows_Helper_1.1.zip"
                helper_zip = package.read_bytes()
                if hashlib.sha256(helper_zip).hexdigest() != "39fa1407ce8bb558143c2470b500244a1564122db26b8010e9d220e7ba679174":
                    raise ValueError("Invalid helper build")
                st.download_button("Скачать помощник Windows 1.1", helper_zip, file_name=package.name, mime="application/zip", on_click="ignore")
                st.markdown("1. Распакуйте весь ZIP в отдельную папку. Запустите TTNHelper.exe и нажмите «Самопроверка».\n2. Перетащите в окно папку с ярлыками или один ярлык. Нажмите «Подготовить папку» и проверьте число готовых Excel.\n3. Нажмите «Скопировать путь». На сайте нажмите кнопку выбора папки выше, вставьте путь в адресную строку окна и подтвердите выбор.")
                st.caption("Помощник создаёт локальные копии и не меняет оригиналы. Если есть пропуски, откройте «Отчёт». EXE без цифровой подписи. Если запуск заблокирован, обратитесь к администратору.")
            except (OSError, ValueError):
                st.warning("Архив помощника недоступен. Попробуйте обновить страницу.")
            st.caption("Для одной открывающейся таблицы можно в Excel выбрать «Файл → Сохранить как» и загрузить копию через «Дополнительные настройки → Способ загрузки → Отдельные Excel».")
        if not entries:
            with st.expander("Как выбрать сетевую папку"):
                st.write("Откройте «Общие ТТН» через привычный ярлык в Проводнике. Нажмите Ctrl + L и Ctrl + C. В окне выбора папки вставьте путь в адресную строку, нажмите Enter и подтвердите выбор. Браузер может запросить разрешение на чтение файлов.")
                st.caption("Если папка недоступна, проверьте доступ к сети компании. Для одного бланка выберите «Отдельные Excel» в дополнительных настройках.")
            st.stop()
        st.caption(f"{entries[0].path.split('/')[0]} · {len(entries):,} Excel · папок с Excel {len({e.folder for e in entries})}".replace(","," "))
    else:
        entries = []
    issues = []
    if source != LARGE_SOURCE:
        st.session_state.pop("large_zip_part",None)
    if source == LARGE_SOURCE:
        entries = large_entries()
        st.info("250 папок первого уровня × 40 Excel = 10 000 документов. Названия части направлений основаны на фото Алёны, остальные смоделированы. Бланки СП-31 создаются при просмотре и выгрузке. Реквизиты вымышлены; не для перевозки.")
        with st.expander("Посмотреть структуру и скачать части каталога"):
            groups=large_groups()
            st.dataframe([{"Папка":folder,"Excel":len(files),"Пример файла":files[0].name} for folder,files in groups.items()],hide_index=True,width="stretch",height=330)
            st.caption("Скачивайте по 25 папок (1 000 Excel). Весь каталог доступен для поиска сразу, скачивать ничего не требуется. Каждый ZIP можно проверить отдельно через загрузку ZIP.")
            part = st.selectbox("Часть каталога",range(1,11),format_func=lambda n:f"Часть {n}: папки {(n-1)*25+1}–{n*25} (1 000 Excel)")
            saved_part = st.session_state.get("large_zip_part")
            if saved_part and saved_part[0]!=part:
                st.session_state.pop("large_zip_part",None)
            if st.button("Подготовить ZIP выбранной части"):
                with st.spinner("Формируем 1 000 Excel…"):
                    st.session_state["large_zip_part"]=(part,large_part_zip(part))
            saved_part = st.session_state.get("large_zip_part")
            if saved_part and saved_part[0]==part:
                st.download_button("Скачать выбранную часть (.zip)",saved_part[1],file_name=f"Симуляция_Общие_ТТН_часть_{part:02d}.zip",mime="application/zip",on_click="ignore")
    elif source == COMPACT_SOURCE:
        entries = demo_entries()
        st.info("Симуляция рабочей папки: 224 бланка СП-31 с естественными названиями организаций, маршрутов и типов. «Деметра Трейдинг» и «НУФ Миллерово» — подтверждённые названия; остальные смоделированы. Реквизиты вымышлены. Не для перевозки.")
        with st.expander("Посмотреть и скачать структуру папок"):
            groups={}
            for e in entries:
                group=groups.setdefault(e.folder,[]); group.append(e.name)
            st.dataframe([{"Папка":folder,"Excel":len(names),"Пример файла":names[0]} for folder,names in sorted(groups.items())],
                         hide_index=True,width="stretch",height=320)
            st.caption("Распакуйте ZIP и выберите папку «Общие ТТН», чтобы повторить те же сценарии на загруженных файлах.")
            if st.button("Подготовить ZIP с 224 Excel"):
                with st.spinner("Формируем папки и файлы…"):
                    st.session_state["demo_zip_sp31_v2"] = demo_zip()
            if "demo_zip_sp31_v2" in st.session_state:
                st.download_button("Скачать симуляцию (.zip)", st.session_state["demo_zip_sp31_v2"], file_name="Симуляция_Общие_ТТН.zip", mime="application/zip")
    elif source == NETWORK_SOURCE:
        st.info("Для общей папки на корпоративном сервере. Облачный сайт не имеет прямого доступа к сети компании. Сначала составьте маленький каталог на рабочем компьютере, затем загружайте только выбранный Excel.")
        helper=(Path(__file__).resolve().parent/"network_catalog.html").read_bytes()
        st.download_button("Скачать помощник сетевой папки (.html)",helper,file_name="network_catalog.html",mime="text/html",on_click="ignore")
        st.markdown("""1. Откройте скачанный HTML в Edge или Chrome, выберите общую папку через Проводник.
2. Скачайте каталог JSON и загрузите его ниже.
3. После поиска вставьте точный относительный путь обратно в помощник, скачайте один Excel и загрузите его в приложение.""")
        st.caption("HTML работает локально. JSON передаёт названия и размеры (не содержимое файлов, не абсолютный сетевой адрес). До 25 000 файлов, JSON до 16 МБ, отдельный Excel до 16 МБ. Доступ к сети и папке остаётся у Windows.")
        manifest=st.file_uploader("Загрузите каталог JSON",type=["json"],key="network_manifest")
        if manifest:
            try:
                raw=manifest.getvalue()
                digest=hashlib.sha256(raw).hexdigest()
                stored=st.session_state.get("manifest_catalog")
                if not stored or stored[0]!=digest:
                    entries=from_manifest(raw)
                    st.session_state["manifest_catalog"]=(digest,entries)
                else:
                    entries=stored[1]
            except Exception as exc:
                st.error(str(exc));st.stop()
    elif source == "Рабочая папка целиком":
        st.caption("Выберите корневую папку «Общие ТТН», а не конкретный файл. Excel из вложенных папок попадут в каталог автоматически. Путь сохраняется относительно выбранной папки. Excel загружаются на сервер приложения для текущего сеанса, не в GitHub.")
        uploads = st.file_uploader("Выберите папку с ТТН", type=["xls", "xlsx"], accept_multiple_files="directory", key="folder_upload")
        if uploads:
            try:
                entries, issues = collect((f.name, f.getvalue()) for f in uploads)
                if entries and all('/' not in e.path for e in entries):
                    st.warning("Браузер не передал вложенные пути. Для поиска по папкам загрузите ZIP целой структуры.")
            except Exception as exc:
                st.error(str(exc)); st.stop()
    elif source == "ZIP с вложенными папками":
        st.caption("Загрузите ZIP общей папки. Приложение составит каталог по названиям и путям (до 10 000 Excel), а откроет только выбранный бланк. ZIP до 128 МБ.")
        archive = st.file_uploader("Загрузите ZIP папки", type=["zip"], max_upload_size=128, key="folder_zip")
        if archive:
            try:
                raw = archive.getvalue()
                digest = hashlib.sha256(raw).hexdigest()
                stored = st.session_state.get("zip_catalog")
                if not stored or stored[0] != digest:
                    entries, issues = from_zip(raw)
                    st.session_state["zip_catalog"] = (digest, entries, issues)
                else:
                    _, entries, issues = stored
            except Exception as exc:
                st.error(f"Не удалось прочитать ZIP: {exc}"); st.stop()
    elif source == "Отдельные Excel":
        uploads = st.file_uploader("Загрузите Excel из рабочей папки", type=["xls", "xlsx"], accept_multiple_files=True, key="single_uploads")
        if uploads:
            try:
                entries, issues = collect((f.name, f.getvalue()) for f in uploads)
            except Exception as exc:
                st.error(str(exc)); st.stop()
for issue in issues[:8]:
    st.warning(issue)
if not entries:
    st.info("Загрузите файлы выбранным способом.")
    st.stop()

catalog_id = st.session_state.folder_index[0] if source == DIRECT_SOURCE else hashlib.sha256((source+"|"+"|".join(e.id for e in entries)).encode()).hexdigest()[:16]
if st.session_state.get("active_catalog_id") != catalog_id:
    st.session_state["active_catalog_id"] = catalog_id
    st.session_state.pop("content_index", None)
    st.session_state.pop("workbook_preview", None)
    st.session_state.pop("compiled_search", None)
is_training_catalog = all(e.simulation_marked for e in entries)
if source != DIRECT_SOURCE:
    folders = len({e.folder for e in entries})
    col_a, col_b = st.columns(2)
    col_a.metric("Excel в каталоге",len(entries),border=True)
    if source == LARGE_SOURCE:
        col_b.metric("Папок первого уровня",N_FOLDERS,border=True)
        st.caption(f"Папок с Excel, включая вложенные: {folders}. Поиск по индексу названий и путей не расходует запросы ИИ.")
    elif source == COMPACT_SOURCE:
        col_b.metric("Папок с Excel",folders,border=True)
    else:
        col_b.metric("Папок с Excel",folders,border=True)
if source == NETWORK_SOURCE:
    st.caption("Поиск по названиям и относительным путям. Содержимое Excel пока не загружено. Обновите JSON после изменения папки.")
elif source not in (LARGE_SOURCE, COMPACT_SOURCE, DIRECT_SOURCE):
    st.caption("Каталог существует только в текущем сеансе. После закрытия сайта или изменения файлов выберите папку заново. Поиск бесплатный; AI API не вызывается.")
    with st.expander("Дополнительно: поиск по содержимому Excel"):
        st.caption("По умолчанию поиск быстрый: название и путь. Если реквизиты есть только внутри файла, можно прочитать текст ячеек всей папки один раз за сеанс (до 5 листов и 220 строк на лист).")
        if len(entries) > 500:
            st.caption("Для большого каталога поиск по путям работает сразу. Индексация текста ограничена 500 файлами за сеанс; при необходимости загрузите меньший ZIP нужного раздела.")
        if st.button("Индексировать текст Excel", disabled=len(entries) > 500):
            index, failed = {}, []
            progress = st.progress(0, text="Читаем файлы…")
            for i, e in enumerate(entries):
                try:
                    index[e.id] = content_text(e)
                except Exception:
                    failed.append(e.path)
                progress.progress((i+1)/len(entries), text=f"Прочитано {i+1} из {len(entries)}")
            st.session_state["content_index"] = (catalog_id,index,failed)
            st.session_state.pop("compiled_search", None)
            progress.empty()
        saved = st.session_state.get("content_index")
        if saved and saved[0] == catalog_id:
            st.success(f"Текст проиндексирован: {len(saved[1])} из {len(entries)} Excel.")
            if saved[2]:
                st.warning(f"Не прочитано: {len(saved[2])}. Поиск по пути для этих документов доступен.")
saved = st.session_state.get("content_index")
contents = saved[1] if saved and saved[0] == catalog_id else None
with st.container(border=True, key="catalog_search_panel"):
    with st.form("search_form_"+catalog_id,border=False):
        search_box, search_action = st.columns([5,1],vertical_alignment="bottom")
        query = search_box.text_input("Сообщение менеджера или ключевые слова", placeholder="Алён, сделай ТТН на РКХП", key=f"search_{catalog_id}")
        search_action.form_submit_button("Найти",type="primary",width="stretch")
    with st.expander("Фильтры поиска"):
        filter_a, filter_b = st.columns(2)
        include_old = filter_a.checkbox("Включить архив и старые формы", value=False, key=f"old_{catalog_id}")
        browse = filter_b.checkbox("Показать весь каталог без поиска", value=False, key=f"all_{catalog_id}")
if browse or (len(entries) == 1 and not query):
    hits = [Hit(e,(),(),0) for e in entries if include_old or not e.archived]
    hits.sort(key=lambda h: h.entry.path.casefold())
else:
    compiled=st.session_state.get("compiled_search")
    if not compiled or compiled[0]!=catalog_id:
        compiled=(catalog_id,SearchIndex(entries,contents))
        st.session_state["compiled_search"]=compiled
    hits = search(entries, query, contents=contents, include_archived=include_old,index=compiled[1])
if not hits:
    st.session_state.pop("workbook_preview", None)
    st.session_state.pop("active_preparation", None)
    if query.strip():
        intent=interpret(query)
        st.warning(intent.error or "Подходящих шаблонов не найдено. Проверьте название получателя, маршрут и тип бланка.")
        search_review(catalog_id,query,[],None,is_training_catalog)
    else:
        st.caption("Например, «Алён, сделай ТТН на РКХП» или «НУФ Миллерово декл СВС».")
    st.stop()

choice, reason = auto_choice(hits, query, contents=contents) if not browse else (None, "")
if not browse and query.strip():
    full=sum(not h.missing for h in hits)
    if full:
        st.caption(f"Найдено подходящих документов: {len(hits)} из {len(entries)}")
    else:
        st.warning(f"Полных совпадений нет. Показано похожих вариантов: {len(hits)}. Проверьте недостающие условия.")
    if choice is not None and hits[0].entry.id!=choice.entry.id:
        hits=[choice]+[h for h in hits if h.entry.id!=choice.entry.id]
    search_review(catalog_id,query,hits,choice,is_training_catalog)

else:
    st.caption(f"Доступно для выбора: {len(hits)} Excel.")
# Large ambiguous sets need a folder-level navigator rather than thousands
# of near-identical Excel options. Do not silently auto-choose after filtering.
if source in (LARGE_SOURCE,NETWORK_SOURCE,DIRECT_SOURCE) and len(hits)>1 and (choice is None or len(hits)>100):
    grouped_hits={}
    for h in hits:
        grouped_hits.setdefault(h.entry.path.split("/")[1] if h.entry.path.count("/")>=2 else "(В корне)",[]).append(h)
    if len(grouped_hits)>1:
        folder_key=hashlib.sha256(json.dumps([catalog_id,query,include_old,browse],ensure_ascii=False).encode()).hexdigest()[:16]
        st.caption(f"Совпадения в {len(grouped_hits)} папках первого уровня.")
        folder_filter=st.selectbox("Уточнить папку среди найденных",["Все найденные направления"]+sorted(grouped_hits),key=f"folder_filter_{folder_key}")
        if folder_filter!="Все найденные направления":
            hits=grouped_hits[folder_filter]
            if choice is None or choice not in hits:
                choice=None
                reason="Папка указана вручную. Посмотрите подходящий бланк и подтвердите его."
    if len(hits)>100:
        pages=(len(hits)+99)//100
        page_key=hashlib.sha256(json.dumps([catalog_id,query,include_old,browse,hits[0].entry.id],ensure_ascii=False).encode()).hexdigest()[:16]
        total_hits=len(hits)
        page=st.selectbox("Страница результатов",range(pages),format_func=lambda n:f"{n*100+1}–{min((n+1)*100,total_hits)} из {total_hits}",key="result_page_"+page_key)
        hits=hits[page*100:page*100+100]
        if choice and choice not in hits:
            choice=None
            reason="На этой странице доступны другие бланки. Проверьте нужный перед выбором."
selection_key = hashlib.sha256(json.dumps([catalog_id,query,include_old,browse,[h.entry.id for h in hits]],ensure_ascii=False).encode()).hexdigest()[:16]
# Previewing another search result must not replace the active template or
# clear any already-entered fields until the user explicitly applies it.
active_key = f"selected_entry_{selection_key}"
explicit = st.session_state.get(active_key)
accepted = next((h for h in hits if h.entry.id == explicit), None)
hit = accepted or choice
if hit is None and len(hits) == 1 and not query.strip() and not hits[0].entry.archived:
    hit = hits[0]

if source == DIRECT_SOURCE:
    st.session_state["folder_active"] = hit.entry.id if hit else None
preview_data = None
viewed_hit = None
with st.container(border=True, key="selected_template_panel"):
    if accepted is not None:
        st.success(f"Шаблон выбран: {hit.entry.name}")
    elif choice is not None:
        st.success(f"Шаблон подобран автоматически: {choice.entry.name}")
        if testing:
            st.caption(reason)
    elif hit is not None:
        st.success(f"Единственный загруженный шаблон: {hit.entry.name}")
    elif reason:
        st.warning(reason)
        if query.strip() and hits and not browse:
            st.info("Лучший кандидат для проверки: "+hits[0].entry.name)
            st.caption(hits[0].entry.folder)
    if hit is None:
        st.caption("Посмотрите подходящий документ и нажмите «Использовать этот шаблон» либо уточните сообщение.")

    if query.strip() and not browse and len(hits)>1:
        with st.expander(f"Похожие варианты — {min(5,len(hits))} первых из {len(hits)}",expanded=hit is None):
            rows=[{"Место":i+1,"Файл":h.entry.name,"Совпадение":h.quality,"Тип":h.variant or "Не указан","Папка":h.entry.folder,"Уточнения":", ".join(h.correction_notes or h.missing) or "—"} for i,h in enumerate(hits[:5])]
            st.dataframe(rows,hide_index=True,width="stretch",height=min(220,42+35*len(rows)))
            st.caption("Ранжирование по совпадениям названия, пути и типа, а не проценты вероятности. Откройте любой вариант ниже.")
    default_index = next((i for i,h in enumerate(hits) if hit is not None and h.entry.id==hit.entry.id), 0 if query.strip() and not browse else None)
    viewed = default_index if len(hits)==1 and default_index is not None else st.selectbox("Какой бланк посмотреть", range(len(hits)), index=default_index,
                          placeholder="Выберите найденный файл для просмотра",
                          format_func=lambda i: f"{i+1}. {hits[i].entry.name} — {hits[i].entry.folder}",
                          key=f"view_{selection_key}")
    viewed_hit = hits[viewed] if viewed is not None else None
    if viewed_hit is not None:
        v = viewed_hit.entry
        if len(hits)==1 or hit is None or v.id!=hit.entry.id:
            st.caption(v.path)
        if query.strip() and not browse and (viewed_hit.correction_notes or viewed_hit.missing):
            evidence="Совпало: "+(", ".join(viewed_hit.matched) or "—")
            if viewed_hit.correction_notes:
                evidence+=" · Возможное написание: "+", ".join(viewed_hit.correction_notes)
            if viewed_hit.missing:
                evidence+=" · Не найдено: "+", ".join(viewed_hit.missing)
            st.caption(evidence)
        if hit is not None and v.id != hit.entry.id:
            st.info("Это просмотр другого варианта. При замене шаблона введённые данные сбросятся.")
        if source == DIRECT_SOURCE:
            preview_data = open_book(v)
        elif v.manifest_size is not None:
            st.caption("Скопируйте точный относительный путь в скачанный HTML-помощник, затем загрузите полученный файл.")
            st.code(v.path,language=None)
            selected_upload=st.file_uploader("Загрузите выбранный Excel",type=["xls","xlsx"],key=f"manifest_file_{catalog_id}_{v.id}")
            if selected_upload:
                try:
                    candidate=selected_upload.getvalue()
                    verify_manifest_upload(v,selected_upload.name,candidate)
                    if st.checkbox("Подтверждаю: это Excel именно по указанному пути",key=f"manifest_confirm_{v.id}_{hashlib.sha256(candidate).hexdigest()[:16]}"):
                        preview_data=candidate
                except ValueError as exc:
                    st.error(str(exc))
        else:
            try:
                preview_data = demo_workbook(v) if v.demo_recipe else v.read_data()
            except Exception:
                st.error("Этот Excel не удалось открыть. Выберите другой найденный файл.")
        if preview_data is not None:
            if v.simulation_marked or is_simulated_workbook(preview_data):
                st.caption("Симуляция: реквизиты вымышлены, файл не предназначен для перевозки.")
            cols = st.columns(2 if hit is not None and v.id == hit.entry.id else 3)
            show_preview = cols[0].button("Показать бланк", key=f"preview_{v.id}", width="stretch")
            cols[1].download_button("Скачать исходный Excel", preview_data, file_name=v.name,
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" if v.name.lower().endswith(".xlsx") else "application/vnd.ms-excel",
                                    key=f"download_original_{v.id}", width="stretch", on_click="ignore")
            if len(cols)==3 and cols[2].button("Использовать этот шаблон", type="primary", key=f"apply_{selection_key}_{v.id}", width="stretch"):
                st.session_state[active_key] = v.id
                st.rerun()

            cached_preview = st.session_state.get("workbook_preview")
            if cached_preview and cached_preview[0] != v.id:
                st.session_state.pop("workbook_preview", None)
                cached_preview = None
            if show_preview or (source==DIRECT_SOURCE and st.session_state.get("folder_preview")==v.id):
                st.session_state.pop("folder_preview",None)
                try:
                    with st.spinner("Открываю печатный вид Excel…"):
                        pages = render_preview(v.name, preview_data)
                    cached_preview = (v.id, pages)
                    st.session_state["workbook_preview"] = cached_preview
                except (RuntimeError, ValueError) as exc:
                    st.warning(str(exc))
            if cached_preview and cached_preview[0] == v.id:
                pages = cached_preview[1]
                st.caption("Предпросмотр печатного вида исходного Excel. Оригинал не изменяется. Оформление в Microsoft Excel может немного отличаться.")
                if len(pages) > 2 and v.name.lower().endswith(".xls"):
                    st.warning("В просмотре исходного XLS больше двух страниц. Проверьте печать готовой копии перед отправкой.")
                if len(pages)==MAX_PAGES:
                    st.warning(f"Показаны только первые {MAX_PAGES} страниц. Для остальных скачайте Excel.")
                if len(pages)>1:
                    page = st.radio("Страница", range(len(pages)), horizontal=True,
                                    format_func=lambda i: f"{i+1} из {len(pages)}", key=f"preview_page_{v.id}")
                else:
                    page = 0
                st.image(pages[page], width="stretch")
                if st.button("Закрыть предпросмотр", key=f"close_preview_{v.id}"):
                    st.session_state.pop("workbook_preview", None)
                    st.rerun()
    else:
        st.session_state.pop("workbook_preview", None)

    with st.expander("Результаты поиска и расположение", expanded=False):
        shown = hits[:40]
        rows = [{"Место":i+1,"Файл":h.entry.name,"Папка":h.entry.folder,"Совпадение":h.quality,"Совпало":", ".join(h.matched) or "—","Не найдено":", ".join(h.missing) or "—"} for i,h in enumerate(shown)]
        cols = ["Место","Файл","Папка","Совпадение","Совпало"] + (["Не найдено"] if any(h.missing for h in shown) else [])
        st.dataframe(rows, column_order=cols, hide_index=True, width="stretch",
            column_config={"Файл":st.column_config.TextColumn("Файл",width="medium"),"Папка":st.column_config.TextColumn("Папка",width="large"),"Совпало":st.column_config.TextColumn("Совпало",width="medium"),"Не найдено":st.column_config.TextColumn("Не найдено",width="medium")},
            height=min(350, 42+35*len(shown)))
        if len(hits)>40:
            st.caption(f"Первые 40 из {len(hits)}. Сузьте запрос при необходимости.")
    if hit is None:
        st.session_state.pop("active_preparation", None)
        st.stop()
    entry = hit.entry
    if viewed_hit is not None and viewed_hit.entry.id != entry.id:
        st.caption("В следующих разделах остаётся выбранный для заполнения бланк: " + entry.name)
if hit.missing and not browse:
    st.warning("Не все слова найдены: " + ", ".join(hit.missing) + ". Проверьте, что это действительно нужный шаблон.")
if entry.archived:
    st.warning("Внимание: выбран файл из архива или папки старых форм.")
is_demo = entry.simulation_marked
if source == DIRECT_SOURCE:
    if entry.id not in st.session_state.get("folder_books",{}):
        st.stop()
    if not viewed_hit or viewed_hit.entry.id!=entry.id:
        preview_data=st.session_state.folder_books[entry.id]
        viewed_hit=hit
if entry.manifest_size is not None and (viewed_hit is None or viewed_hit.entry.id!=entry.id or preview_data is None):
    st.info("Для заполнения загрузите и подтвердите именно выбранный Excel в разделе просмотра выше.")
    st.stop()
try:
    data = preview_data if viewed_hit is not None and viewed_hit.entry.id==entry.id and preview_data is not None else (demo_workbook(entry) if entry.demo_recipe else entry.read_data())
    is_demo = is_demo or is_simulated_workbook(data)
    template = inspect_template(entry.name,data)
except Exception as exc:
    st.error(f"Не удалось прочитать выбранный Excel: {exc}"); st.stop()
if is_demo:
    st.warning("Симуляция. Не используйте этот бланк для реальной перевозки.")
# Choose the variant only when the file name did not reliably identify it.
# The field map requires verified captions and merged cells, not colors.
if template.variant == "Другой шаблон" and template.layout_recognized:
    selected_type = st.selectbox("Вариант ТТН", ["Укажите вариант", "ПРОВОЗ", "декл СВС"],
                                 key="variant_" + template.id)
    if selected_type != "Укажите вариант":
        template = inspect_template(entry.name, data, selected_type)
    else:
        st.info("Структура СП-31 найдена. Укажите вариант, чтобы определить, какие реквизиты меняются.")
        st.stop()
for warning in template.warnings:
    st.warning(warning)
if template.detection == "structure":
    st.caption("Поля определены по подписям и структуре бланка. Цвет ячеек не важен.")
# Unfamiliar layouts and ambiguous fields can still be handled by the
# operator, rather than silently writing into unverified coordinates.
allow_manual = st.checkbox("Указать дополнительные поля вручную" if template.fields else
                           "Настроить поля этого бланка вручную", value=not template.fields,
                           key="manual_open_" + template.id + template.variant)
if allow_manual:
    with st.expander("Настройка полей", expanded=not template.fields):
        st.caption("Выберите нужный реквизит и ячейки из исходного бланка. "
                   "Один реквизит будет записан во все явно выбранные ячейки. "
                   "Не выбирайте поля водителя, получателя, подписи или постоянные реквизиты.")
        try:
            options = manual_candidates(template)
            selected_roles = st.multiselect("Какие данные нужно изменить?", list(MANUAL_ROLES),
                    format_func=MANUAL_ROLES.get,key="manual_roles_"+template.id+template.variant)
            selections = []
            for role in selected_roles:
                indices = [i for i,t in enumerate(options) if role!="manager_phone" or t.original]
                chosen = st.multiselect(MANUAL_ROLES[role], indices,
                    format_func=lambda i: f"{options[i].sheet}!{options[i].address} — {options[i].original[:110] or '(пустая ячейка)'}",
                    key="manual_cells_"+template.id+template.variant+role)
                selections.extend((role,options[i]) for i in chosen)
            if selections:
                template = add_manual_fields(template,selections)
        except ValueError as exc:
            st.error(str(exc))
            st.stop()
if not template.fields:
    st.info("Для незнакомого бланка укажите поля выше или скачайте исходный Excel без изменений.")
    st.stop()
st.success(f"Шаблон: {template.variant} · Изменяемых полей: {len(template.fields)}")

# A second request can automatically select the same workbook. Never reuse
# the first request's values, confirmations or downloaded result.
field_map = [(f.key,[(t.sheet,t.address,t.kind) for t in f.targets]) for f in template.fields]
prefix = hashlib.sha256(json.dumps([catalog_id,query,entry.id,template.id,template.variant,field_map],ensure_ascii=False).encode()).hexdigest()[:20]
def new_document():
    st.session_state["document_revision"] = st.session_state.get("document_revision",0)+1
    for key in list(st.session_state.keys()):
        if key.startswith(("value_", "keep_", "crm_", "onec_", "manager_", "candidates_", "confirmed_")):
            del st.session_state[key]
    st.session_state.pop("generated", None)
    st.session_state.pop("result_preview", None)

if st.session_state.get("active_preparation") != prefix:
    new_document()
    st.session_state["active_preparation"] = prefix

# Rotate widget keys too: Streamlit can otherwise restore text from the browser.
prefix += "_" + str(st.session_state.get("document_revision",0))
st.button("Очистить поля для новой ТТН", on_click=new_document,help="Удалит введённые значения и подтверждения. Сам бланк и папка останутся.")
st.divider()
st.subheader("2. Источники данных")
with st.expander("Вставить данные заявки, партнёра или менеджера", expanded=provider!="Без ИИ"):
    c1,c2 = st.columns(2)
    with c1:
        crm = st.text_area("Битрикс24 — заявка / карточка партнёра", height=130, key=f"crm_{prefix}")
        onec = st.text_area("1С — дополнительные данные", height=110, key=f"onec_{prefix}")
    with c2:
        manager = st.text_area("Дополнительные указания менеджера (текст / расшифровка)", height=130, key=f"manager_{prefix}", help="Сообщение из поиска тоже учитывается при извлечении.")
        st.caption("Вставляйте только сведения, относящиеся к текущей ТТН. Номер заявки 1С не равен номеру ТТН; организация, заказчик и грузоотправитель — отдельные роли.")
    sources = {"Битрикс": crm, "1С": onec, "Менеджер": "\n".join(x for x in (query, manager) if x.strip())}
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
                        st.session_state[idx] = format_field_value(field.key, candidates[field.key]["value"])
                st.success(f"Найдено {len(candidates)} полей. Сверьте предложенные значения ниже.")
            except Exception as e:
                st.error(str(e))
    else:
        st.caption("Можно скопировать сведения в поля вручную. ИИ необязателен.")
st.divider()
st.subheader("3. Изменяемые поля")
st.caption("Подтвердите каждое новое значение. Данные прежнего рейса не копируются автоматически.")

values = {}
keep = set()
candidates = st.session_state.get(f"candidates_{prefix}", {})
for f in template.fields:
    with st.container(border=True):
        a,b = st.columns([3,1],vertical_alignment="center")
        with a:
            key = f"value_{prefix}_{f.key}"
            if f.key.startswith(("organization", "sender", "loading_address")):
                value = st.text_area(f.label, key=key, height=85)
            else:
                value = st.text_input(f.label, key=key)
            values[f.key] = format_field_value(f.key, value)
            if values[f.key] != value.strip():
                st.caption("В бланке (без переносов строк):")
                st.text(values[f.key])
            if f.key in candidates:
                data = candidates[f.key]
                st.caption(f"ИИ: {data['source']} · «{data['evidence'][:200]}» — проверьте.")
        with b:
            if st.checkbox("Оставить исходное", key=f"keep_{prefix}_{f.key}"):
                keep.add(f.key)
        with st.expander("Исходное значение и ячейки"):
            for t in f.targets:
                st.write(f"{t.sheet}!{t.address}: {t.original or '— пусто —'}")

st.divider()
st.subheader("4. Проверка и скачивание")
errors = validate(template.fields, values, keep)
st.progress((len(template.fields)-sum(1 for f in template.fields if f.key not in keep and not values.get(f.key, '').strip()))/len(template.fields),
            text="Заполнение выбранных полей")
if errors:
    with st.expander(f"Осталось проверить полей — {len(errors)}"):
        for error in errors:
            st.write(error)
else:
    st.success("Все выбранные поля заполнены или подтверждены.")
st.caption("Ячейки, не включённые в подтверждённый список, не изменяются. Данные водителя оставьте без изменений. В пилоте скачивание формирует .xlsx.")
fingerprint = hashlib.sha256(json.dumps(["0.16.1", prefix, values, sorted(keep)], ensure_ascii=False, sort_keys=True).encode()).hexdigest()
confirmed = st.checkbox("Проверила маршрут, реквизиты, новые значения и исходные поля, оставленные без изменений.",
                        key=f"confirmed_{prefix}_{fingerprint}")
if st.button("Сформировать ТТН", type="primary", disabled=bool(errors) or not confirmed, width="stretch"):
    try:
        with st.spinner("Создаю копию и проверяю записанные ячейки…"):
            result, changes = generate(template, values, keep)
        st.session_state.pop("result_preview", None)
        st.session_state["generated"] = (fingerprint, result, changes)
        st.success("Копия подготовлена. Перед передачей проверьте печатный вид в Excel.")
    except Exception as e:
        st.error(str(e))
generated = st.session_state.get("generated")
if generated and generated[0] == fingerprint and confirmed:
    if generated[2]:
        st.dataframe(generated[2], width="stretch", hide_index=True)
    else:
        st.caption("Все выбранные значения были оставлены исходными.")
    st.download_button("Скачать ТТН (.xlsx)", generated[1],
                       file_name=f"{'СИМУЛЯЦИЯ_' if is_demo else ''}{Path(template.name).stem}_ТТН.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       type="primary", width="stretch", on_click="ignore")

    if st.button("Посмотреть заполненную ТТН", key="check_print_" + fingerprint):
        try:
            with st.spinner("Готовлю печатный вид заполненной копии…"):
                st.session_state["result_preview"] = (fingerprint, render_preview("result.xlsx", generated[1]))
        except (RuntimeError, ValueError):
            st.warning("Предпросмотр недоступен. Скачайте готовую копию и проверьте печать в Excel.")
    rendered = st.session_state.get("result_preview")
    if rendered and rendered[0] == fingerprint:
        st.caption("Печатный вид заполненной копии. В Excel разбиение на страницы может отличаться.")
        if len(rendered[1]) > 2:
            st.warning("Копия занимает больше двух страниц. Проверьте масштаб и область печати в Excel.")
        for i, image in enumerate(rendered[1], 1):
            st.image(image, caption=f"Страница {i}", width="stretch")
