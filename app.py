import csv
import json
import io
import os
import secrets
import string
import zipfile
from datetime import datetime

from flask import Flask, Response, flash, make_response, redirect, render_template, request, send_file, session, url_for
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import check_password_hash, generate_password_hash

try:
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    from openpyxl.styles import Alignment, Font
except ImportError:
    Workbook = None
    get_column_letter = None


app = Flask(__name__, static_folder="assets")
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "dev-change-this-secret")
app.config["SQLALCHEMY_DATABASE_URI"] = os.environ.get("DATABASE_URL", "sqlite:///online_excel.db")
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False

db = SQLAlchemy(app)
SAMPLE_CONTRIBUTOR_KEY = "__sample__"


class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    sheets = db.relationship("Sheet", backref="owner", cascade="all, delete-orphan")


class Sheet(db.Model):
    # JSON array of Excel-like ranges used by the editable/sample table UI.
    # Kept on the sheet so merged layouts survive reloads and are visible publicly.
    merged_ranges = db.Column(db.Text, nullable=False, default="[]")
    id = db.Column(db.Integer, primary_key=True)
    owner_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    title = db.Column(db.String(160), nullable=False)
    public_id = db.Column(db.String(20), unique=True, nullable=False, index=True)
    row_limit = db.Column(db.Integer, nullable=True)
    allow_extra_rows = db.Column(db.Boolean, default=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    columns = db.relationship("SheetColumn", backref="sheet", cascade="all, delete-orphan", order_by="SheetColumn.position")
    rows = db.relationship("SheetRow", backref="sheet", cascade="all, delete-orphan")


class SheetColumn(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    sheet_id = db.Column(db.Integer, db.ForeignKey("sheet.id"), nullable=False)
    name = db.Column(db.String(120), nullable=False)
    parent_name = db.Column(db.String(120), nullable=True)
    position = db.Column(db.Integer, nullable=False)


class SheetRow(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    sheet_id = db.Column(db.Integer, db.ForeignKey("sheet.id"), nullable=False)
    contributor_key = db.Column(db.String(64), nullable=False, index=True)
    position = db.Column(db.Integer, nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    cells = db.relationship("SheetCell", backref="row", cascade="all, delete-orphan")


class SheetCell(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    row_id = db.Column(db.Integer, db.ForeignKey("sheet_row.id"), nullable=False)
    column_id = db.Column(db.Integer, db.ForeignKey("sheet_column.id"), nullable=False)
    value = db.Column(db.Text, default="")


def current_user():
    user_id = session.get("user_id")
    return User.query.get(user_id) if user_id else None


@app.context_processor
def inject_user():
    return {"current_user": current_user()}


def require_login():
    if not current_user():
        flash("Avval hisobga kiring.", "warning")
        return redirect(url_for("signin"))
    return None


def generate_public_id():
    alphabet = string.ascii_letters + string.digits
    while True:
        public_id = "".join(secrets.choice(alphabet) for _ in range(16))
        if not Sheet.query.filter_by(public_id=public_id).first():
            return public_id


def contributor_key_for(sheet):
    cookie_name = f"sheet_{sheet.public_id}_visitor"
    key = request.cookies.get(cookie_name)
    return key or secrets.token_urlsafe(24)


def contributor_rows_for(sheet, contributor_key):
    return SheetRow.query.filter_by(
        sheet_id=sheet.id,
        contributor_key=contributor_key,
    ).order_by(SheetRow.position).all()


def sample_rows_for(sheet):
    return contributor_rows_for(sheet, SAMPLE_CONTRIBUTOR_KEY)


def parse_columns(raw):
    columns = []
    for item in raw.splitlines():
        text = item.strip()
        if not text:
            continue
        parent_name = None
        name = text
        if ">" in text:
            parent_name, name = [part.strip() for part in text.split(">", 1)]
        elif "::" in text:
            parent_name, name = [part.strip() for part in text.split("::", 1)]
        columns.append({"name": name or text, "parent_name": parent_name or None})
    if not columns:
        columns = [{"name": "Ustun 1", "parent_name": None}]
    return columns


def columns_text(columns):
    lines = []
    for column in columns:
        if column.parent_name:
            lines.append(f"{column.parent_name} > {column.name}")
        else:
            lines.append(column.name)
    return "\n".join(lines)


def header_groups(columns):
    # A completely flat sheet needs only one header row. Returning standalone
    # columns as groups would render the same title twice, one under another.
    if not any(column.parent_name for column in columns):
        return []
    groups = []
    has_parent = any(column.parent_name for column in columns)
    if not has_parent:
        return groups
    for column in columns:
        group_name = column.parent_name or column.name
        if groups and groups[-1]["name"] == group_name:
            groups[-1]["span"] += 1
        else:
            groups.append({
                "name": group_name,
                "span": 1,
                "single": not column.parent_name,
            })
    return groups


def normalize_export_value(value):
    return "\n".join(part.strip() for part in value.split("&&")) if value else ""


def sheet_matrix(sheet, rows):
    # Normalize legacy/non-contiguous grouped columns before building exports.
    source_columns = list(sheet.columns)
    grouped_columns = []
    seen_parents = set()
    for source_column in source_columns:
        if not source_column.parent_name:
            grouped_columns.append(source_column)
        elif source_column.parent_name not in seen_parents:
            seen_parents.add(source_column.parent_name)
            grouped_columns.extend(
                candidate for candidate in source_columns
                if candidate.parent_name == source_column.parent_name
            )
    # The remainder of this helper reads sheet.columns, so expose the normalized
    # in-memory order without changing any cell values.
    sheet.columns[:] = grouped_columns
    columns = list(sheet.columns)
    data = []
    for row in sorted(rows, key=lambda item: item.position):
        cells = {cell.column_id: normalize_export_value(cell.value) for cell in row.cells}
        data.append([cells.get(column.id, "") for column in columns])
    return columns, data


def export_header_names(columns):
    return [
        f"{column.parent_name} - {column.name}" if column.parent_name else column.name
        for column in columns
    ]


def save_cells(sheet, contributor_key):
    rows = SheetRow.query.filter_by(sheet_id=sheet.id, contributor_key=contributor_key).all()
    row_map = {row.position: row for row in rows}
    columns = list(sheet.columns)
    requested_rows = int(request.form.get("row_count", "1") or 1)
    max_rows = requested_rows if sheet.allow_extra_rows else min(requested_rows, sheet.row_limit or requested_rows)

    for position in range(max_rows):
        row = row_map.get(position)
        if not row:
            row = SheetRow(sheet=sheet, contributor_key=contributor_key, position=position)
            db.session.add(row)
            db.session.flush()
        existing = {cell.column_id: cell for cell in row.cells}
        for column in columns:
            field = f"cell_{position}_{column.id}"
            value = request.form.get(field, "").strip()
            cell = existing.get(column.id)
            if cell:
                cell.value = value
            else:
                db.session.add(SheetCell(row=row, column_id=column.id, value=value))
    db.session.commit()


@app.route("/")
def index():
    if current_user():
        return redirect(url_for("my_sheets"))
    return render_template("index.html")


@app.route("/signup/", methods=["GET", "POST"])
@app.route("/singup/", methods=["GET", "POST"])
def signup():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        if len(username) < 3 or len(password) < 6:
            flash("Login kamida 3, parol kamida 6 belgidan iborat bo'lishi kerak.", "danger")
        elif User.query.filter_by(username=username).first():
            flash("Bu login band.", "danger")
        else:
            user = User(username=username, password_hash=generate_password_hash(password))
            db.session.add(user)
            db.session.commit()
            session["user_id"] = user.id
            return redirect(url_for("my_sheets"))
    return render_template("signup.html")


@app.route("/signin/", methods=["GET", "POST"])
def signin():
    if request.method == "POST":
        user = User.query.filter_by(username=request.form.get("username", "").strip()).first()
        if user and check_password_hash(user.password_hash, request.form.get("password", "")):
            session["user_id"] = user.id
            return redirect(url_for("my_sheets"))
        flash("Login yoki parol noto'g'ri.", "danger")
    return render_template("signin.html")


@app.route("/logout/")
def logout():
    session.clear()
    return redirect(url_for("index"))


@app.route("/mysheets/")
def my_sheets():
    guard = require_login()
    if guard:
        return guard
    sheets = Sheet.query.filter_by(owner_id=current_user().id).order_by(Sheet.created_at.desc()).all()
    return render_template("mysheets.html", sheets=sheets)


@app.route("/newsheet/", methods=["GET", "POST"])
def new_sheet():
    guard = require_login()
    if guard:
        return guard
    if request.method == "POST":
        title = request.form.get("title", "").strip() or "Yangi jadval"
        columns = parse_columns(request.form.get("columns", ""))
        unlimited = request.form.get("unlimited") == "on"
        row_limit = None if unlimited else max(1, int(request.form.get("row_limit", "1") or 1))
        sheet = Sheet(
            owner=current_user(),
            title=title,
            public_id=generate_public_id(),
            row_limit=row_limit,
            allow_extra_rows=unlimited,
        )
        db.session.add(sheet)
        db.session.flush()
        for index, name in enumerate(columns):
            db.session.add(SheetColumn(sheet=sheet, name=name["name"], parent_name=name["parent_name"], position=index))
        db.session.commit()
        return redirect(url_for("edit_sheet", sheet_id=sheet.id))
    return render_template("newsheet.html")


@app.route("/mysheets/<int:sheet_id>/", methods=["GET", "POST"])
def edit_sheet(sheet_id):
    guard = require_login()
    if guard:
        return guard
    sheet = Sheet.query.get_or_404(sheet_id)
    if sheet.owner_id != current_user().id:
        flash("Bu jadval sizga tegishli emas.", "danger")
        return redirect(url_for("my_sheets"))
    if request.method == "POST":
        action = request.form.get("action")
        if action == "settings":
            sheet.title = request.form.get("title", sheet.title).strip() or sheet.title
            sheet.allow_extra_rows = request.form.get("unlimited") == "on"
            sheet.row_limit = None if sheet.allow_extra_rows else max(1, int(request.form.get("row_limit", "1") or 1))
        elif action == "columns":
            names = parse_columns(request.form.get("columns", ""))
            for column in list(sheet.columns):
                db.session.delete(column)
            db.session.flush()
            for index, name in enumerate(names):
                db.session.add(SheetColumn(sheet=sheet, name=name["name"], parent_name=name["parent_name"], position=index))
        elif action == "refresh_link":
            sheet.public_id = generate_public_id()
        elif action == "data":
            rows = SheetRow.query.filter(
                SheetRow.sheet_id == sheet.id,
                SheetRow.contributor_key != SAMPLE_CONTRIBUTOR_KEY,
            ).all()
            row_map = {row.id: row for row in rows}
            columns = list(sheet.columns)
            for row_id, row in row_map.items():
                existing = {cell.column_id: cell for cell in row.cells}
                for column in columns:
                    value = request.form.get(f"owner_cell_{row_id}_{column.id}", "").strip()
                    cell = existing.get(column.id)
                    if cell:
                        cell.value = value
                    else:
                        db.session.add(SheetCell(row=row, column_id=column.id, value=value))
        elif action == "sample":
            sample_rows = sample_rows_for(sheet)
            for row in sample_rows:
                db.session.delete(row)
            db.session.flush()
            columns = list(sheet.columns)
            row_count = max(1, int(request.form.get("sample_row_count", "1") or 1))
            for position in range(row_count):
                row = SheetRow(sheet=sheet, contributor_key=SAMPLE_CONTRIBUTOR_KEY, position=position)
                db.session.add(row)
                db.session.flush()
                for column in columns:
                    value = request.form.get(f"sample_cell_{position}_{column.id}", "").strip()
                    db.session.add(SheetCell(row=row, column_id=column.id, value=value))
        db.session.commit()
        return redirect(url_for("edit_sheet", sheet_id=sheet.id))
    rows = SheetRow.query.filter(
        SheetRow.sheet_id == sheet.id,
        SheetRow.contributor_key != SAMPLE_CONTRIBUTOR_KEY,
    ).order_by(SheetRow.contributor_key, SheetRow.position).all()
    return render_template("edit_sheet.html", sheet=sheet, rows=rows, sample_rows=sample_rows_for(sheet))


@app.route("/mysheets/<int:sheet_id>/delete/", methods=["POST"])
def delete_sheet(sheet_id):
    guard = require_login()
    if guard:
        return guard
    sheet = Sheet.query.get_or_404(sheet_id)
    if sheet.owner_id == current_user().id:
        db.session.delete(sheet)
        db.session.commit()
    return redirect(url_for("my_sheets"))


@app.route("/sheets/<public_id>/", methods=["GET", "POST"])
def public_sheet(public_id):
    sheet = Sheet.query.filter_by(public_id=public_id).first_or_404()
    contributor_key = contributor_key_for(sheet)
    if request.method == "POST":
        save_cells(sheet, contributor_key)
        flash("Ma'lumotlar saqlandi.", "success")
    rows = contributor_rows_for(sheet, contributor_key)
    min_rows = sheet.row_limit or max(1, len(rows))
    row_count = max(min_rows, len(rows), int(request.args.get("rows", min_rows)))
    response = make_response(render_template(
        "public_sheet.html",
        sheet=sheet,
        rows=rows,
        sample_rows=sample_rows_for(sheet),
        row_count=row_count,
        contributor_key=contributor_key,
    ))
    response.set_cookie(f"sheet_{sheet.public_id}_visitor", contributor_key, max_age=60 * 60 * 24 * 365, httponly=True, samesite="Lax")
    return response


@app.route("/sheets/<public_id>/export/<fmt>/")
def export_public(public_id, fmt):
    sheet = Sheet.query.filter_by(public_id=public_id).first_or_404()
    contributor_key = contributor_key_for(sheet)
    rows = contributor_rows_for(sheet, contributor_key)
    return export_rows(sheet, rows, fmt)


@app.route("/mysheets/<int:sheet_id>/export/<fmt>/")
def export_owner(sheet_id, fmt):
    guard = require_login()
    if guard:
        return guard
    sheet = Sheet.query.get_or_404(sheet_id)
    if sheet.owner_id != current_user().id:
        return redirect(url_for("my_sheets"))
    rows = SheetRow.query.filter(
        SheetRow.sheet_id == sheet.id,
        SheetRow.contributor_key != SAMPLE_CONTRIBUTOR_KEY,
    ).all()
    return export_rows(sheet, rows, fmt)


def export_rows(sheet, rows, fmt):
    columns, data = sheet_matrix(sheet, rows)
    filename = sheet.title.replace(" ", "_")
    if fmt == "csv":
        output = io.StringIO()
        writer = csv.writer(output)
        writer.writerow(export_header_names(columns))
        writer.writerows(data)
        return Response(output.getvalue(), mimetype="text/csv", headers={"Content-Disposition": f"attachment; filename={filename}.csv"})
    if fmt == "xlsx" and Workbook:
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "Jadval"
        groups = header_groups(columns)
        if groups:
            column_index = 1
            for group in groups:
                start = column_index
                end = column_index + group["span"] - 1
                worksheet.cell(row=1, column=start, value=group["name"])
                if group.get("single"):
                    worksheet.merge_cells(
                        start_row=1,
                        start_column=start,
                        end_row=2,
                        end_column=start,
                    )
                elif end > start:
                    worksheet.merge_cells(
                        start_row=1,
                        start_column=start,
                        end_row=1,
                        end_column=end,
                    )
                column_index = end + 1
            worksheet.append([
                column.name if column.parent_name else ""
                for column in columns
            ])
        else:
            worksheet.append([column.name for column in columns])
        for row in data:
            worksheet.append(row)
        if groups and get_column_letter:
            for index in range(1, len(columns) + 1):
                worksheet.column_dimensions[get_column_letter(index)].width = 18
        output = io.BytesIO()
        export_header_rows = 2 if groups else 1
        style_excel_worksheet(worksheet, header_rows=export_header_rows)
        workbook.save(output)
        output.seek(0)
        return send_file(
            output,
            as_attachment=True,
            download_name=f"{filename}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    if fmt == "zip":
        output = io.BytesIO()
        with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
            grouped = {}
            for row in rows:
                grouped.setdefault(row.contributor_key, []).append(row)
            for index, contributor_rows in enumerate(grouped.values(), start=1):
                csv_output = io.StringIO()
                writer = csv.writer(csv_output)
                contributor_columns, contributor_data = sheet_matrix(sheet, contributor_rows)
                writer.writerow(export_header_names(contributor_columns))
                writer.writerows(contributor_data)
                archive.writestr(f"{index}-{filename}.csv", csv_output.getvalue())
        output.seek(0)
        return send_file(output, as_attachment=True, download_name=f"{filename}.zip", mimetype="application/zip")
    flash("XLSX uchun openpyxl o'rnatilishi kerak.", "warning")
    return redirect(request.referrer or url_for("my_sheets"))


@app.context_processor
def inject_table_helpers():
    return {"columns_text": columns_text, "header_groups": header_groups}


def ensure_schema():
    db.create_all()
    if db.engine.url.get_backend_name() != "sqlite":
        return
    with db.engine.connect() as connection:
        rows = connection.exec_driver_sql("PRAGMA table_info(sheet_column)").fetchall()
        names = {row[1] for row in rows}
        if "parent_name" not in names:
            connection.exec_driver_sql("ALTER TABLE sheet_column ADD COLUMN parent_name VARCHAR(120)")
            connection.commit()


def ensure_merge_schema():
    if db.engine.url.get_backend_name() != "sqlite":
        return
    with db.engine.begin() as connection:
        columns = {
            row[1] for row in connection.execute(db.text("PRAGMA table_info(sheet)"))
        }
        if "merged_ranges" not in columns:
            connection.execute(
                db.text("ALTER TABLE sheet ADD COLUMN merged_ranges TEXT NOT NULL DEFAULT '[]'")
            )


with app.app_context():
    ensure_schema()
    ensure_merge_schema()


@app.post("/mysheets/<int:sheet_id>/merge-layout/")
def save_merge_layout(sheet_id):
    user = current_user()
    if not user:
        return redirect(url_for("signin"))
    sheet = Sheet.query.filter_by(id=sheet_id, owner_id=user.id).first_or_404()
    payload = request.get_json(silent=True) or {}
    raw_ranges = payload.get("ranges", [])
    clean_ranges = []
    if isinstance(raw_ranges, list):
        for item in raw_ranges[:200]:
            if not isinstance(item, dict):
                continue
            try:
                r1, c1 = max(0, int(item["r1"])), max(0, int(item["c1"]))
                r2, c2 = max(0, int(item["r2"])), max(0, int(item["c2"]))
            except (KeyError, TypeError, ValueError):
                continue
            r1, r2 = sorted((r1, r2))
            c1, c2 = sorted((c1, c2))
            if r1 == r2 and c1 == c2:
                continue
            clean_ranges.append({"r1": r1, "c1": c1, "r2": r2, "c2": c2})
    sheet.merged_ranges = json.dumps(clean_ranges, separators=(",", ":"))
    db.session.commit()
    return {"ok": True, "ranges": clean_ranges}


def apply_saved_excel_merges(worksheet, sheet, header_rows=1):
    try:
        ranges = json.loads(sheet.merged_ranges or "[]")
    except (TypeError, ValueError):
        ranges = []
    for item in ranges:
        try:
            start_row = header_rows + int(item["r1"]) + 1
            end_row = header_rows + int(item["r2"]) + 1
            start_column = int(item["c1"]) + 1
            end_column = int(item["c2"]) + 1
            if start_row != end_row or start_column != end_column:
                worksheet.merge_cells(
                    start_row=start_row, start_column=start_column,
                    end_row=end_row, end_column=end_column,
                )
        except (KeyError, TypeError, ValueError):
            continue


def style_excel_worksheet(worksheet, header_rows=1):
    """Apply a consistent readable style to exported Excel worksheets."""
    body_font = Font(name="Times New Roman", size=14)
    header_font = Font(name="Times New Roman", size=14, bold=True)
    centered = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row in worksheet.iter_rows():
        for cell in row:
            cell.font = header_font if cell.row <= header_rows else body_font
            cell.alignment = centered

    for column_number in range(1, worksheet.max_column + 1):
        values = []
        for row_number in range(1, worksheet.max_row + 1):
            value = worksheet.cell(row_number, column_number).value
            if value is not None:
                values.extend(str(value).splitlines())
        longest = max((len(value) for value in values), default=0)
        letter = get_column_letter(column_number)
        worksheet.column_dimensions[letter].width = min(max(longest + 3, 12), 35)

    for row_number in range(1, worksheet.max_row + 1):
        worksheet.row_dimensions[row_number].height = 30


if __name__ == "__main__":
    app.run(debug=True)
