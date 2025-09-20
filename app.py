import os
import datetime as dt
from typing import Union
from flask import (
    Flask,
    render_template,
    url_for,
    request,
    g,
    redirect,
    session,
    send_file,
    Response,
    flash,
)
from datetime import datetime
import tempfile
from wtforms import StringField, SubmitField, FileField
from database import getDatabase
from werkzeug.security import generate_password_hash, check_password_hash
from flask_wtf import FlaskForm# type: ignore
from werkzeug.utils import secure_filename
from wtforms.validators import InputRequired
import docx
from docx import Document
from docx.shared import RGBColor
import re


app = Flask(__name__)
app.config["SECRET_KEY"] = os.urandom(
    24)# create a secret key with 24 characters.It is from operating system
folders = ["BlueColor(need changes)", "NoColor(no need changes)"]
baseFolderPath = r"E:\quiz_app\static\files"
app.config["UPLOAD_FILE"] = os.path.join(baseFolderPath, "folders")


class UploadFileForm(FlaskForm):
    file = FileField(
        "file", validators=[InputRequired()])# This defines a file input field in the form. It allows the user to upload a file.
    submit = SubmitField("Upload")


@app.context_processor
def base() -> dict:
    form = SearchForm()  # instance of form called search form.
    return dict(form=form)  # key is form and value is the instance of search form


class SearchForm(FlaskForm):
    search = StringField("search", validators=[InputRequired()])
    submit = SubmitField("submit")

@app.teardown_appcontext
def close_database(
    error,):# if there is an error, it will shows an error.and this function close database connection
    if hasattr(g, "quizapp_db"):
        g.quizapp_db.close()
    return error


def get_currect_user():
    user_result = None  # will hold the reasult of database query if any user login
    if "user" in session:
        user = session["user"]
        db = getDatabase()
        user_cursor = db.execute(
            "select * from user where name = ?", [user])# it selects, when name column matches the value of the variable user
        user_result = user_cursor.fetchone()
    return user_result  # return the matching user_result


@app.route("/")
def index():
    user = get_currect_user()
    return render_template("home.html", user=user, folders=folders)


@app.route("/login", methods=["POST", "GET"])
def login() -> Union[Response, str]:
    user = get_currect_user()
    error = None
    if request.method == "POST":
        name = request.form["name"]
        password = request.form["password"]
        db = getDatabase()
        fetchperson_cursor = db.execute("SELECT * FROM user WHERE name = ?", [name])
        personfromdatabase = fetchperson_cursor.fetchone()
        if personfromdatabase:
            if check_password_hash(personfromdatabase["password"], password):
                session["user"] = personfromdatabase["name"]
            return render_template(
                "login.html", error=error)# Render with error message here
    return render_template("login.html", user=user, error=error)


@app.route("/register", methods=["POST", "GET"])
def register() -> Union[Response, str]:
    user = get_currect_user()
    error = None
    if request.method == "POST":
        db = getDatabase()
        name = request.form["name"]
        password = request.form["password"]
        user_fetching = db.execute("select * from user where name = ?", [name])
        existing_user = user_fetching.fetchone()
        if existing_user:
            error = "This username is already taken, please select another username."
        hashed_password = generate_password_hash(password)
        db.execute(
            "INSERT INTO user (name, password, teacher, admin) VALUES (?, ?, ?, ?)",
            [name, hashed_password, "0", "0"],
        )
        db.commit()
        session["user"] = name
    return render_template("register.html", user=user, error=error)


@app.route("/allusers", methods=["POST", "GET"])
def allusers() -> Union[Response, str]:
    user = get_currect_user()
    db = getDatabase()
    user_cursor = db.execute("select * from user")
    all_user = user_cursor.fetchall()
    return render_template(
        "allusers.html", user=user, allusers=all_user, user_cursor=user_cursor
    )


def getTimeStampString(tSec: float):
    tobj = dt.datetime.fromtimestamp(tSec)
    tStr = dt.datetime.strftime(tobj, "%Y-%m-%d %H:%M:%S")
    return tStr


def getReadablleByteSize(num, suffix="B"):
    for unit in ["", "k", "G", "T", "P", "E", "Z"]:
        if abs(num) < 1024.0:
            return "%.1f%s%s" % (num, unit, suffix)
        num /= 1024.0
    return "%.1f%s%s" % (num, "Y", suffix)


def fileObjectFromScan(x):
    fIcon = "bi bi-folder-fill" if os.path.isdir(x.path) else "bi bi-file-earmark"
    fileStat = x.stat()
    fBytes = (
        getReadablleByteSize(fileStat.st_size) if not os.path.isdir(x.path) else "N/A"
    )
    fTime = (
        getTimeStampString(fileStat.st_mtime) if not os.path.isdir(x.path) else "N/A"
    )
    return {"name": x.name, "size": fBytes, "mTime": fTime, "fIcon": fIcon}


@app.route("/select", methods=["POST", "GET"])
def select():
    folders = [
        name for name in os.listdir(baseFolderPath)
        if os.path.isdir(os.path.join(baseFolderPath, name))
    ]
    # get the selected folder or default to the first one
    selected_folder = request.args.get("folder", folders[0] if folders else "")
    folder_path = os.path.join(baseFolderPath, selected_folder)
    files = []
    if os.path.isdir(folder_path):
        for file_name in os.listdir(folder_path):
            file_path = os.path.join(folder_path, file_name)
            if os.path.isfile(file_path):
                file_info = {
                    "name": file_name,
                    "mTime": datetime.fromtimestamp(
                        os.path.getmtime(file_path)
                    ).strftime("%Y-%m-%d"),
                    "size": getReadablleByteSize(os.path.getsize(file_path)),
                }
                files.append(file_info)
    return render_template(
        "files.html",
        files=files,
        folders=folders,
        selected_folder=selected_folder,
    )

def fullFilePath(filename):
    for folder_path in folders:
        folder_path = os.path.join(baseFolderPath, folder_path)
        file_path = os.path.join(folder_path, filename)
        if os.path.isdir(folder_path):
            files = os.listdir(folder_path)
            for file in files:
                full_path = os.path.join(folder_path, file)
                if full_path == file_path and file.endswith(".docx"):
                    return full_path
    return None

@app.route("/reports", methods=["POST", "GET"])
def reports():
    form = UploadFileForm()
    filename = request.args.get("filename")
    if filename:
        full_path = fullFilePath(filename)
    if form.validate_on_submit():
        if form.file.data:
            file = form.file.data
            uploaded_filename = secure_filename(file.filename)
            upload_folder = request.form.get("folder_choice")
            if upload_folder not in folders:
                flash("Invalid folder selected!", "danger")
                return render_template("home.html", form=form)
            upload_folder_path = os.path.join(baseFolderPath, upload_folder)
            os.makedirs(upload_folder_path, exist_ok=True)
            full_path = os.path.join(upload_folder_path, uploaded_filename)
            if os.path.exists(full_path):
                flash(f"File {uploaded_filename} already exists!", "danger")
                return render_template("home.html", form=form)
            file.save(full_path)
            flash(f"File {uploaded_filename} uploaded successfully!", "success")
            return redirect(url_for("select", filename=uploaded_filename))
    return render_template("home.html", form=form)

@app.route("/search", methods=["GET", "POST"])
def search():
    form = SearchForm()
    search_result = {}
    files = []
    if form.validate_on_submit():
        search_term = form.search.data
        for folder in folders:
            folder_path = os.path.join(baseFolderPath, folder)
            if os.path.isdir(folder_path):
                all_files = os.listdir(folder_path)
                for file in all_files:
                    if search_term.lower() in file.lower() and file.endswith(".docx"):
                        full_path = fullFilePath(file)
                        if full_path:
                            files.append({
                                "name": file,
                                "path": full_path
                            })

        search_result["search"] = search_term
    return render_template(
        "search.html",
        form=form,
        search_result=search_result,
        files=files
    )


def append_blue_text(runs, blue_texts):
    for run in runs:
        if run.font.color and run.font.color.rgb:
            r, g, b = run.font.color.rgb
            if b > r and b > g:
                text = run.text.strip()
                if text:
                    blue_texts.append(text)
    return blue_texts

def extract_header_table(doc, blue_texts_table_header):
    seen_pairs = set(blue_texts_table_header)
    for section in doc.sections:
        header = section.header
        for table in header.tables:
            if len(table.rows) < 2:
                #return extract_header_table_has_one_row(doc, blue_texts_table_header)
                pass
            label_row = table.rows[0]
            value_row = table.rows[1]
            for i in range(min(len(label_row.cells), len(value_row.cells))):
                label_cell = label_row.cells[i]
                value_cell = value_row.cells[i]
                label_blue_text= ""
                for paragraph in label_cell.paragraphs:
                    blue_text = append_blue_text(paragraph.runs, [])
                    if blue_text:
                        label_blue_text += " ".join(blue_text) + " "
                label_blue_text = label_blue_text.strip()

                value_blue_text = ""
                for paragraph in value_cell.paragraphs:
                    blue_text = append_blue_text(paragraph.runs, [])
                    if blue_text:
                        value_blue_text += " ".join(blue_text) + " "
                value_blue_text = value_blue_text.strip()

                if value_blue_text in ["00.00.0000", "XX.XX.XXXX", "dd . mm . yyyy"]:
                    continue
                cleaned_value = re.sub(r"\s+", "", value_blue_text)
                if re.match(r"^\d{2}\.\d{2}\.\d{4}$", cleaned_value):
                    continue
                if label_blue_text and value_blue_text:
                    if (label_blue_text, value_blue_text) not in seen_pairs:
                        blue_texts_table_header.append({
                            "label": label_blue_text,
                            "value": value_blue_text,
                            "is_label_blue": True,
                        })
                        seen_pairs.add((label_blue_text, value_blue_text))

                elif value_blue_text:
                    label_block_text = label_cell.text.strip()
                    if label_block_text and (label_block_text, value_blue_text) not in seen_pairs:
                        blue_texts_table_header.append({
                            "label": label_block_text,
                            "value": value_blue_text,
                            "is_label_blue": False,
                        })
                        seen_pairs.add((label_block_text, value_blue_text))
        break
    return blue_texts_table_header


def extract_paragraph(doc, blue_texts_paragraph):
    found_ziel = False
    for para in doc.paragraphs:
        if para.style.name == "Heading 1" and para.text.strip() in [
            "Ziel",
            "target",
            "Zweck",
            "Ergebnis der 0-Serienprüfung",
            "Projektbezeichnung",
            "Lösungsvariante 1",
            "Scope",
            "Beschreibung des Produkts",
            "Ziele und Festlegungen",
            "Goals and specifications",
            "Grund für Recherche",
            "List of Figures",
            "Gegenstand",
            "Überprüfung der Entwicklungsvorgaben",
            "Zusammenfassung / Summary",
            "Checkliste / Checklist",
            "Grundlagen für diese Entwicklungsbewertung",
            "Intended Uses überprüfen",
            "Ziele und Festlegungen",
            "Promotional content",
            "Welche Aufgabe soll gelöst werden",
            "Zweck und Abgrenzung",
            "Zweck / Purpose",
            "Geltungsbereich und mitgeltende Dokumente",
            "Zweck & Geltungsbereich / Purpose & Scope",

        ]:
            break
        break_keywords = (
            "Projekt", "Ziel", "Grundlagen für diese Entwicklungsbewertung",
            "Vorbereitung ALIGNED Elements für das aktuelle Projekt:",
            "Table of Content", "Aim", "Content", "List of Figures",
            "Zweck", "XXXX", "Purpose", "ARTIKEL-BEZEICHNUNG",
            "MD-Gruppe Nr", "MD Gruppe Nummer und Bezeichnung",
            "Produktgruppenbezeichnung",
            "Vorliegendes QMF erlaubt die Ausgestaltung PVAL-spezifischer Formulare,",
            "dd mm jjjj", "Anhang", "Fallbeschreibung",
            "Vorliegendes QMF erlaubt die Ausgestaltung CDE-spezifischer Formulare",
            "The following text shall be ", "dd.mm.yyyy", "der Prüfung des Produktes", "Auszufüllen von ", "XXX /Bilddokumentationen","Hinweise zum Verteiler: ",

        )
        if any(keyword in para.text for keyword in break_keywords):
            break
        blue_texts_paragraph = append_blue_text(para.runs, blue_texts_paragraph)
        if found_ziel:
            break
    return blue_texts_paragraph


def extract_table_content(doc, blue_texts_table, updated_values):
    seen_text = set()
    skip_texts = {
        "Historie",
        "History",
        "F.X.Xb",
        "Art. Nr.",
        "Part",
        "Antragsteller:",
        "Anzahl",
        "Nr. der Anweisung zur Equipment-Qualifizierung:",
        "Nr. der derzeit gültigen Equipment-Qualifizierung:",
        "CDE-Nummer*",
        "Schulungsthema",
        "Nr. der Anweisung zur Prozessvalidierung:",
        "Datalogger konnte nicht vollständig ausgelesen werden.Die Messperiode wurde nicht vollständig erfasst.",
        "Nr. des derzeit gültigen Design Transfers:",
        "AN-Nummer(bzw. LH-Nr.)",
        "Customer ",
        "MM-Nr.: ",
        "Projektnummer ",
        "Kurzbeschreibung",
        "Beschreibung",
        "Nummer Sonderfreigabe",
        "Auszufüllen durch Antragsteller:",
        "MM-Nr.:",
        "Nummer",
        "Project name",
        "AN-Nummer (bzw. LH-Nr.)",
        "Projekt Name:",
        "Beschreibung der Abweichung",
        "Project name:",
        "Problembeschreibung(Problem Description)",
        "U0000",
        "Kollektivunterschrift Einfügen FIRMA XY",
        "Collective Signing Authority Enter COMPANY XY",
        "NC",
        "Projektbezeichnung",
        "Lieferant Text",
        "Dokumente aus dem „DHF“",
        "Grundlagen, Vorschriften und Richtlinien:",
    }
    continue_texts = {"Auftraggeber:", "Lastenheft", "0 Ja", "Projektnummer", "I Ja", "II Ja", "III Ja", "IV Ja"}

    for table in doc.tables:
        for row in table.rows:
            row_text = []
            row_has_blue = label_is_blue = value_is_blue = False
            for cell in row.cells:
                full_cell_text = " ".join(
                    p.text.strip() for p in cell.paragraphs
                ).strip()
                if full_cell_text in skip_texts:
                    return blue_texts_table
                elif full_cell_text in continue_texts:
                    continue
                elif value_is_blue =="U0000":
                    break

                blue_text = []
                for p in cell.paragraphs:
                    blue_text += append_blue_text(p.runs, [])

                full_blue_text = " ".join(blue_text).strip()
                is_blue = bool(full_blue_text)

                if len(row_text) == 0:
                    label_is_blue = is_blue
                elif len(row_text) == 1:
                    value_is_blue = is_blue
                if is_blue:
                    row_has_blue = True

                row_text.append(full_cell_text)

            if row_has_blue and len(row_text) >= 2:
                label, value = row_text[0].strip(), row_text[1].strip()
                updated_label = updated_values.get(f"label_{label}", label)
                updated_value = updated_values.get(f"value_{value}", value)
                if (label, value) not in seen_text:
                    blue_texts_table.append(
                        {
                            "label": updated_label,
                            "value": updated_value,
                            "is_label_blue": label_is_blue,
                            "is_value_blue": value_is_blue,
                        }
                    )
                    seen_text.add((label, value))
    return blue_texts_table


def extract_footer(doc, blue_texts=[]):
    for section in doc.sections:
        footer = section.footer
        for paragraph in footer.paragraphs:
            for run in paragraph.runs:
                blue_texts = append_blue_text(paragraph.runs, blue_texts)
    return blue_texts

def update_word_table_header(doc, updated_values_header):
    header_label_index_counter = 1
    header_value_index_counter = 1
    for section in doc.sections:
        header = section.header
        for table in header.tables:
            if len(table.rows) < 2:
                #return update_table_header_has_one_row(doc, updated_values_header)
                pass
            label_row = table.rows[0]
            value_row = table.rows[1]
            if len(label_row.cells) >= 1 and len(value_row.cells) >= 1:
                label_cells = label_row.cells
                value_cells = value_row.cells
                blue_label_texts_header = []
                for cell in label_cells:
                    for paragraph in cell.paragraphs:
                        blue_label_texts_header = append_blue_text(
                            paragraph.runs, blue_label_texts_header
                        )
                blue_value_texts_header = []
                for cell in value_cells:
                    for paragraph in cell.paragraphs:
                        blue_value_texts_header = append_blue_text(
                            paragraph.runs, blue_value_texts_header
                        )
                if blue_label_texts_header or blue_value_texts_header:
                    label_key = f"header_label_{header_label_index_counter}"
                    value_key = f"header_value_{header_value_index_counter}"
                    updated = set()
                    if (
                        label_key in updated_values_header
                        and blue_label_texts_header
                    ):
                        new_label = updated_values_header[label_key]
                        for cell in label_cells:
                            for paragraph in cell.paragraphs:
                                for original_text in blue_label_texts_header:
                                    if original_text in updated:
                                        continue
                                    for run in paragraph.runs:
                                        if original_text in run.text:
                                            run.text = run.text.replace(
                                                original_text, new_label
                                            )
                                            updated.add(original_text.strip())
                                        break
                                    break
                                break
                    if (
                        value_key in updated_values_header
                        and blue_value_texts_header
                    ):
                        new_value = updated_values_header[value_key]
                        for cell in value_cells:
                            for paragraph in cell.paragraphs:
                                for original_text in blue_value_texts_header:
                                    if original_text in updated:
                                        continue
                                    for run in paragraph.runs:
                                        if original_text in run.text:
                                            run.text = run.text.replace(
                                                original_text, new_value
                                            )
                                            updated.add(original_text.strip())
                                        break
                                    break
                                break
                    header_label_index_counter += 1
                    header_value_index_counter += 1

def update_word_table_content(doc, updated_values):
    index_counter = 1
    for table in doc.tables:
        for row in table.rows:
            if len(row.cells) >= 2:
                label_cell = row.cells[0]
                value_cell = row.cells[1]

                blue_label_texts = []
                blue_value_texts = []
                for paragraph in label_cell.paragraphs:
                    blue_label_texts = append_blue_text(
                        paragraph.runs, blue_label_texts
                    )
                for paragraph in value_cell.paragraphs:
                    blue_value_texts = append_blue_text(
                        paragraph.runs, blue_value_texts
                    )
                if blue_label_texts or blue_value_texts:
                    label_key = f"label_{index_counter}"
                    value_key = f"value_{index_counter}"
                    updated = set()
                    combined_blue_values = "/".join(blue_value_texts)
                    if label_key in updated_values and blue_label_texts:
                        for paragraph in label_cell.paragraphs:
                            for x, original_blue_text in enumerate(blue_label_texts):
                                if x < len(blue_label_texts) - 1:
                                    continue
                                if original_blue_text in updated:
                                    continue
                                for run in paragraph.runs:
                                    if original_blue_text in run.text:
                                        run.text = updated_values[label_key]
                                        updated.add(run.text.strip())
                    elif value_key in updated_values and blue_value_texts:
                        normalized_blue = [s.strip().upper() for s in blue_value_texts]
                        for paragraph in value_cell.paragraphs:
                            if normalized_blue == ["N", "/", "A"]:
                                joined_blue_value = "".join(s.strip() for s in blue_value_texts)
                                full_text = "".join(run.text for run in paragraph.runs)
                                if joined_blue_value in full_text:
                                    new_text = full_text.replace(joined_blue_value, updated_values[value_key])
                                    for run in paragraph.runs:
                                        run.text = ""
                                    if paragraph.runs:
                                        paragraph.runs[0].text = new_text
                                    else:
                                        paragraph.add_run(new_text)

                                    updated.add(joined_blue_value)
                                    break
                            for i, original_blue_text in enumerate(blue_value_texts):
                                if i < len(blue_value_texts) - 1:
                                    continue
                                if original_blue_text in updated:
                                    continue
                                for run in paragraph.runs:
                                    if original_blue_text in run.text:
                                        run.text = run.text.replace(
                                            original_blue_text,
                                            updated_values[value_key],
                                        )
                                        updated.add(original_blue_text.strip())
                        index_counter += 1


@app.route("/download/<filename>", methods=["GET", "POST"])
def download_file(filename):
    full_path = fullFilePath(filename)
    if full_path is None or not os.path.exists(full_path):
        message = f"File {filename} not found."
        return render_template("edit.html", message=message, filename=filename)
    blue_texts_table_header = []
    blue_texts_table_content = []
    blue_texts_paragraph = []
    updated_values = {}
    updated_values_header = {}
    doc = Document(full_path)
    if request.method == "POST":
        for key, value in request.form.items():
            if key.startswith("header_label_") or key.startswith("header_value_"):
                updated_values_header[key] = value.strip()
            elif key.startswith("label_") or key.startswith("value_"):
                updated_values[key] = value.strip()
        update_word_table_header(doc, updated_values_header)
        update_word_table_content(doc, updated_values)
        #doc.save(full_path)
        with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
            temp_path = tmp.name
            doc.save(temp_path)
        return send_file(
            temp_path,
            as_attachment=True,
            download_name=filename,
        )
    blue_texts_table_header = extract_header_table(doc,blue_texts_table_header)
    blue_texts_table_content = extract_table_content(
        doc, blue_texts_table_content, updated_values
    )
    blue_texts_paragraph = extract_paragraph(doc, blue_texts_paragraph)
    blue_texts_paragraph = extract_footer(doc, blue_texts_paragraph)
    return render_template(
        "edit.html",
        filename=filename,
        blue_texts_table_header=blue_texts_table_header,
        blue_texts_table_content=blue_texts_table_content,
        blue_texts_paragraph=blue_texts_paragraph,
    )

@app.route("/delete/<filename>", methods=["GET"])
def delete_file(filename):
    deleted = False
    for folder_name in folders:
        folder_path = os.path.join(baseFolderPath, folder_name)
        if os.path.isdir(folder_path):
            all_files = os.listdir(folder_path)
            for file in all_files:
                if file == filename:
                    file_path = os.path.join(folder_path, file)
                    os.remove(file_path)
                    deleted = True
    if deleted:
        print(f"Flashing success message for deleting {filename}")
        flash(f"{filename} deleted successfully!", "success")
    return redirect(url_for('select'))


@app.route("/logout")
def logout():
    session.pop("user", None)
    return redirect(url_for("index"))


if __name__ == "__main__":
    app.run(debug=True)
