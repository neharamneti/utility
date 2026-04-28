import pandas as pd
from flask import Flask, render_template, request, send_file
import os
import io

app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)


# ==========================================================
# NORMALIZATION
# ==========================================================

def normalize(text):
    return str(text).strip().lower().replace(" ", "").replace("_", "")


# ==========================================================
# FIND KEY COLUMN
# ==========================================================

def find_key_column(df):
    normalized_columns = [(col, normalize(col)) for col in df.columns]

    # Prefer exact KEY first, then key followed by digits, then any key substring
    for col, norm in normalized_columns:
        if norm == "key":
            return col

    for col, norm in normalized_columns:
        if norm.startswith("key") and norm[3:].isdigit():
            return col

    for col, norm in normalized_columns:
        if "key" in norm:
            return col

    raise ValueError("KEY column not found")


# ==========================================================
# READ EXCEL (SCAN ALL SHEETS + ALL ROWS)
# ==========================================================

def read_excel_with_key(file):

    file_bytes = file.read()
    excel_data = pd.ExcelFile(io.BytesIO(file_bytes))

    for sheet_name in excel_data.sheet_names:

        df_no_header = pd.read_excel(
            excel_data,
            sheet_name=sheet_name,
            header=None
        )

        for row_index in range(len(df_no_header)):

            row_values = df_no_header.iloc[row_index].astype(str)
            normalized_row = row_values.apply(normalize)

            if any("key" in str(cell) for cell in normalized_row.values):

                df = pd.read_excel(
                    excel_data,
                    sheet_name=sheet_name,
                    header=row_index
                )

                key_col = find_key_column(df)

                return df, key_col

    raise ValueError(
        "KEY column not found in any sheet of the Excel file."
    )


# ==========================================================
# PAGE 1 - HOME
# ==========================================================

@app.route("/")
def home():
    return render_template("home.html")


# ==========================================================
# PAGE 2 - CREATE KEY
# ==========================================================
@app.route("/create-key", methods=["GET", "POST"])
def create_key():
    if request.method == "POST":
        file = request.files.get("file")
        cols = request.form.get("columns")
        if not file or file.filename == "":
            return "Excel file missing", 400
        if not cols:
            return "Column names missing", 400
        file.seek(0)
        df = pd.read_excel(file)
        column_map = {normalize(col): col for col in df.columns}
        user_columns = [c.strip() for c in cols.split(",")]
        actual_columns = []
        missing = []
        for col in user_columns:
            norm = normalize(col)
            if norm in column_map:
                actual_columns.append(column_map[norm])
            else:
                missing.append(col)
        if missing:
            return f"Missing columns: {missing}", 400

        # SCA preset: enforce only these fields for KEY1 when user selected/input SCA columns
        sca_key1_fields = ["issue_severity", "problem_title", "problem_id", "project_target", "asset_name"]
        norm_user = [normalize(c) for c in user_columns]

        if set(norm_user) == set([normalize(f) for f in sca_key1_fields]):
            # Use only the SCA fields (in the defined order) to build KEY
            required = [normalize(f) for f in sca_key1_fields]
            missing_sca = [f for f in required if f not in column_map]
            if missing_sca:
                return f"Missing columns for SCA KEY: {missing_sca}", 400
            df["KEY"] = df[[column_map[f] for f in required]].apply(
                lambda x: "|".join([str(v).strip() if not pd.isna(v) else "" for v in x]), axis=1
            )
        else:
            # Default: combine the user-selected columns in the given order
            df["KEY"] = df[actual_columns].apply(lambda x: "|".join([str(v).strip() if not pd.isna(v) else "" for v in x]), axis=1)

        output_path = os.path.join(UPLOAD_FOLDER, "key_output.xlsx")
        df.to_excel(output_path, index=False)
        return send_file(output_path, as_attachment=True)

    return render_template("create_key.html")

# ==========================================================
# PAGE 3 - DUPLICATE CHECK
# ==========================================================

@app.route("/duplicate", methods=["GET", "POST"])
def duplicate():

    if request.method == "POST":

        base_files = request.files.getlist("ayio")
        new_file = request.files.get("ayio2")

        if not base_files or all(f.filename == "" for f in base_files):
            return "Base files missing", 400

        if not new_file or new_file.filename == "":
            return "Comparison file missing", 400

        key_to_file = {}  # Track which file each key came from
        base_rows = []  # Collect all base rows for later output

        # ---------- BASE FILES ----------
        for file in base_files:
            try:
                df, key_col = read_excel_with_key(file)

                df[key_col] = df[key_col].astype(str).str.strip()

                for idx, row in df.iterrows():
                    key = row[key_col]
                    normalized_key = normalize(key)  # Convert to lowercase for comparison
                    if normalized_key not in key_to_file:
                        key_to_file[normalized_key] = file.filename

                    row_data = row.to_dict()
                    row_data["_Source_File"] = file.filename
                    row_data["_Source_Key_Column"] = key_col
                    row_data["_Normalized_Key"] = normalized_key
                    if key_col != "KEY":
                        row_data["KEY"] = key
                    base_rows.append(row_data)

            except Exception as e:
                return f"Error in base file '{file.filename}': {str(e)}", 400

        # ---------- NEW FILE ----------
        try:
            comp_df, comp_key_col = read_excel_with_key(new_file)

            comp_df[comp_key_col] = comp_df[comp_key_col].astype(str).str.strip()

            # Normalize key column name for output and comparison
            if comp_key_col != "KEY":
                comp_df["KEY"] = comp_df[comp_key_col]
                comp_df = comp_df.drop(columns=[comp_key_col], errors='ignore')
                comp_key_col = "KEY"

        except Exception as e:
            return f"Error in comparison file: {str(e)}", 400

        # ---------- DUPLICATE CHECK ----------
        comp_df["Status"] = comp_df[comp_key_col].apply(
            lambda x: "Duplicate" if normalize(x) in key_to_file else "New"
        )
        
        comp_df["Found_In_File"] = comp_df[comp_key_col].apply(
            lambda x: key_to_file.get(normalize(x), "")
        )

        output_path = os.path.join(UPLOAD_FOLDER, "duplicate_output.xlsx")

        duplicate_keys = set(comp_df[comp_df['Status'] == 'Duplicate'][comp_key_col].astype(str).apply(normalize))
        matched_base_rows = [row for row in base_rows if row["_Normalized_Key"] in duplicate_keys]
        matched_base_df = pd.DataFrame(matched_base_rows)

        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            comp_df.to_excel(writer, sheet_name="NewFile", index=False)
            matched_base_df.to_excel(writer, sheet_name="ExistingMatches", index=False)

        # Save data for dashboard
        dashboard_data = {
            'total_rows': len(comp_df),
            'new_count': len(comp_df[comp_df['Status'] == 'New']),
            'duplicate_count': len(comp_df[comp_df['Status'] == 'Duplicate']),
            'file_breakdown': comp_df[comp_df['Status'] == 'Duplicate']['Found_In_File'].value_counts().to_dict()
        }
        
        import json
        dashboard_path = os.path.join(UPLOAD_FOLDER, "dashboard_data.json")
        with open(dashboard_path, 'w') as f:
            json.dump(dashboard_data, f)

        return send_file(output_path, as_attachment=True)

    return render_template("duplicate.html")


# ==========================================================
# PAGE 4 - DASHBOARD
# ==========================================================

@app.route("/dashboard")
def dashboard():
    dashboard_path = os.path.join(UPLOAD_FOLDER, "dashboard_data.json")
    
    if not os.path.exists(dashboard_path):
        return render_template("dashboard.html", data=None, error="No analysis data available. Please run duplicate check first.")
    
    import json
    try:
        with open(dashboard_path, 'r') as f:
            data = json.load(f)
        return render_template("dashboard.html", data=data, error=None)
    except Exception as e:
        return render_template("dashboard.html", data=None, error=f"Error loading dashboard: {str(e)}")


# ==========================================================
# RUN APP
# ==========================================================

if __name__ == "__main__":
    app.run(debug=True)