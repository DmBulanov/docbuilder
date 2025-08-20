from flask import Flask, render_template, request, redirect, url_for, send_file, abort, session, jsonify
from pathlib import Path
from io import BytesIO
from datetime import datetime
import json
from docxtpl import DocxTemplate
from docx import Document as DocxDocument
import html as htmllib
from typing import List

BASE_DIR      = Path(__file__).resolve().parent
TEMPLATES_DIR = BASE_DIR / "templates"
SCHEMAS_DIR   = BASE_DIR / "schemas"
SRC_DIR       = BASE_DIR / "templates_src"

app = Flask(__name__, template_folder=str(TEMPLATES_DIR))
app.secret_key = "replace_me_with_random_secret_key"

def load_schema(name: str):
    p = SCHEMAS_DIR / f"{name}.json"
    if not p.exists():
        abort(404, f"Schema not found: {p}")
    return json.loads(p.read_text(encoding="utf-8"))

@app.route("/")
def index():
    items = []
    for p in SCHEMAS_DIR.glob("*.json"):
        try:
            data = json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            data = {}
        items.append({
            "slug": p.stem,
            "title": data.get("menu_title") or data.get("title") or p.stem
        })
    items.sort(key=lambda x: x["title"].lower())
    return render_template("index.html", templates=items)

@app.route("/fill/<template_name>", methods=["GET","POST"])
def fill(template_name: str):
    schema = load_schema(template_name)
    sections = schema["sections"]
    total = len(sections)

    # user-facing label
    display_title = schema.get("menu_title") or schema.get("title") or template_name

    try:
        step = int(request.args.get("step","1"))
    except ValueError:
        step = 1
    step = max(1, min(step, total))
    section = sections[step-1]

    key = f"answers::{template_name}"
    answers = session.get(key, {})

    if request.method == "POST":
        # Regular fields or special attachments step
        if section.get("kind") == "attachments":
            raw = request.form.get("attachments_json", "[]")
            try:
                parsed = json.loads(raw)
            except Exception:
                parsed = []
            if not isinstance(parsed, list):
                parsed = []
            answers["attachments"] = [str(x).strip() for x in parsed if str(x).strip()]
            # Persist normalized user applications to session for DOCX context
            session["applications"] = _dedup_preserve_order([_normalize_item(str(x)) for x in parsed])
        else:
            for f in section["fields"]:
                answers[f["name"]] = request.form.get(f["name"], "")
        session[key] = answers

        if "prev" in request.form:
            return redirect(url_for("fill", template_name=template_name, step=step-1))
        if "next" in request.form:
            return redirect(url_for("fill", template_name=template_name, step=step+1))
        if "download" in request.form:
            ctx = {**answers, "today": datetime.today().strftime("%d.%m.%Y")}
            # Applications text for DOCX template
            ctx["applications"] = apps_as_text()
            src = SRC_DIR / f"{template_name}.docx"
            if not src.exists():
                abort(404, f"Template not found: {src}")
            tpl = DocxTemplate(str(src))
            tpl.render(ctx)
            buf = BytesIO(); tpl.save(buf); buf.seek(0)
            # Force-replace Applications block in the final DOCX to avoid duplicates/misplacement
            try:
                doc = DocxDocument(buf)
                # Always remove any old 'Приложени...' block and insert a fresh one before signature
                _remove_existing_apps_section(doc)
                anchor = _find_signature_paragraph(doc)
                block = []
                block.append(doc.add_paragraph(""))
                block.append(doc.add_paragraph("Приложения:"))
                for item in apps_items():
                    para = doc.add_paragraph(item)
                    try:
                        para.style = "List Number"
                    except Exception:
                        pass
                    block.append(para)
                if anchor is not None:
                    for para in block:
                        anchor._p.addprevious(para._p)
                else:
                    pass
                out = BytesIO(); doc.save(out); out.seek(0)
                return send_file(out, as_attachment=True, download_name=f"{template_name}.docx")
            except Exception:
                buf.seek(0)
                return send_file(buf, as_attachment=True, download_name=f"{template_name}.docx")

    applications_text = apps_as_text()
    cur_preview_html, full_preview_html = build_previews_html(schema, section, answers, applications_text)

    return render_template(
        "fill.html",
        template_name=template_name,          # slug for URLs
        template_label=display_title,         # RU title for UI
        sections=[s.get("title","") for s in sections],
        section=section,
        step=step,
        total=total,
        answers=answers,
        cur_preview=cur_preview_html,
        full_preview=full_preview_html,
        applications_text=applications_text,
        applications=session.get("applications", [])
    )

def build_previews_html(schema: dict, section: dict, answers: dict, applications_text: str | None = None):
    def apply_ctx(text: str) -> str:
        if not text:
            return ""
        out = text
        for k, v in answers.items():
            rep = (v if (v is not None and str(v).strip() != "") else f'<span class="empty-field">________</span>')
            out = out.replace("{{"+k+"}}", str(rep))
        import re
        out = re.sub(r"{{\s*([a-zA-Z0-9_]+)\s*}}", r'<span class="empty-field">________</span>', out)
        out = out.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "<br>")
        return out

    cur_html  = apply_ctx(section.get("preview","") or "")
    full_html = apply_ctx(schema.get("preview_text","") or "")
    # Note: do not append applications here; preview template renders applications_text separately
    return cur_html, full_html

# Live HTML preview
@app.post("/preview/<template_name>")
def preview(template_name: str):
    schema = load_schema(template_name)
    sections = schema["sections"]

    data = request.get_json(silent=True) or {}
    step = int(data.get("step", 1))
    step = max(1, min(step, len(sections)))
    section = sections[step-1]

    key = f"answers::{template_name}"
    answers = dict(session.get(key, {}))
    delta = data.get("form", {})
    applications_text = _collect_applications_for_preview(delta)
    for k, v in delta.items():
        if k != "attachments_json":
            answers[k] = v

    cur_html, full_html = build_previews_html(schema, section, answers, applications_text)
    return jsonify({"cur_preview": cur_html, "full_preview": full_html, "applications_text": applications_text})

# Autosave for navigation without submit
@app.post("/autosave/<template_name>")
def autosave(template_name: str):
    schema = load_schema(template_name)
    sections = schema["sections"]
    data = request.get_json(silent=True) or {}
    step = int(data.get("step", 1))
    step = max(1, min(step, len(sections)))
    section = sections[step-1]

    key = f"answers::{template_name}"
    answers = dict(session.get(key, {}))

    form_delta = data.get("form", {})
    allowed = {f["name"] for f in section.get("fields", [])}
    for k, v in form_delta.items():
        if k in allowed:
            answers[k] = v
    # Special handling for applications (attachments step)
    if section.get("kind") == "attachments" and "attachments_json" in form_delta:
        try:
            parsed = json.loads(form_delta.get("attachments_json") or "[]")
        except Exception:
            parsed = []
        if not isinstance(parsed, list):
            parsed = []
        session["applications"] = _dedup_preserve_order([_normalize_item(str(x)) for x in parsed])

    session[key] = answers
    return jsonify({"ok": True, "saved": list(form_delta.keys())})

def _normalize_item(s: str) -> str:
    s = (s or "").strip()
    if s.endswith("."):
        s = s[:-1].rstrip()
    s = " ".join(s.split())
    return s

def _dedup_preserve_order(items: List[str]) -> List[str]:
    seen: set[str] = set()
    out: List[str] = []
    for x in items:
        if x and x not in seen:
            seen.add(x)
            out.append(x)
    return out

def apps_items() -> List[str]:
    base = [
        "паспорт",
        "доверенность на представителя",
        "диплом о высшем юридическом образовании",
    ]
    user_apps = session.get("applications", [])
    
    # Нормализуем все элементы для сравнения
    base_norm = [_normalize_item(x) for x in base]
    user_norm = [_normalize_item(str(x)) for x in user_apps]
    
    # Создаем множество для быстрого поиска базовых элементов
    base_set = set(base_norm)
    
    # Фильтруем пользовательские приложения, убирая дубли с базовыми
    filtered_user = []
    for user_item in user_apps:
        user_norm_item = _normalize_item(str(user_item))
        if user_norm_item not in base_set:
            filtered_user.append(user_item)
    
    # Объединяем: базовые + отфильтрованные пользовательские
    all_items = base + filtered_user
    return all_items

def apps_as_text() -> str:
    items = apps_items()
    return "\n".join(f"{i+1}. {item}" for i, item in enumerate(items))

def _collect_applications_for_preview(form_delta: dict | None) -> str:
    base = [
        "паспорт",
        "доверенность на представителя",
        "диплом о высшем юридическом образовании",
    ]
    if form_delta and "attachments_json" in form_delta:
        try:
            parsed = json.loads(form_delta.get("attachments_json") or "[]")
        except Exception:
            parsed = []
        user_apps = parsed if isinstance(parsed, list) else []
    else:
        user_apps = session.get("applications", [])
    base_norm = [_normalize_item(x) for x in base]
    user_norm = [_normalize_item(str(x)) for x in user_apps]
    all_items = _dedup_preserve_order(base_norm + user_norm)
    return "\n".join(f"{i+1}. {item}" for i, item in enumerate(all_items))

def _find_signature_paragraph(doc: DocxDocument):
    for p in doc.paragraphs:
        t = (p.text or "").strip().lower()
        if t.startswith("представител") or ("подпись" in t):
            return p
    return None

def _remove_existing_apps_section(doc: DocxDocument) -> None:
    start_idx = None
    for i, p in enumerate(doc.paragraphs):
        if (p.text or "").strip().lower().startswith("приложени"):
            start_idx = i
            break
    if start_idx is None:
        return
    end_idx = None
    for j in range(start_idx + 1, len(doc.paragraphs)):
        t = (doc.paragraphs[j].text or "").strip().lower()
        if not t or any(k in t for k in ["представител", "подпись"]):
            end_idx = j
            break
    if end_idx is None:
        end_idx = start_idx + 1
    for k in range(end_idx - 1, start_idx - 1, -1):
        p = doc.paragraphs[k]
        el = p._element
        el.getparent().remove(el)

if __name__ == "__main__":
    app.run(debug=True)