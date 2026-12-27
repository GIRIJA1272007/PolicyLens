import streamlit as st
import pandas as pd
import sqlite3
import fitz
import re
import hashlib
import json
import io
import os
from docx import Document
from datetime import date, datetime

# ============================================================
# POLICYLENS — complete replacement app.py
# Existing database: policylens.db (additive schema upgrades)
# ============================================================

st.set_page_config(page_title="PolicyLens", page_icon="🔍", layout="wide")

# Keep the database beside this app.py, regardless of the folder used to launch Streamlit.
APP_DIR = os.path.dirname(os.path.abspath(__file__))
DB = os.path.join(APP_DIR, "policylens.db")

# Six compact navigation areas; every existing module is retained.
NAVIGATION_GROUPS = {
    "Overview": ["Dashboard"],
    "Policy Management": ["Policy Workspace", "Policy Library", "Rule Explorer"],
    "Policy Intelligence": [
        "Conflict Review", "Policy Failure Intelligence", "AI Insights & Recommendations"
    ],
    "Business Intelligence": [
        "Business Data", "Data Intelligence", "Cross-Policy & Business Data Intelligence"
    ],
    "Validation & Impact": [
        "Policy Validation", "Advanced Validation", "Policy Change Impact Simulator"
    ],
    "Monitoring & Reports": ["Findings History", "Reports"],
}

# ----------------------------- DATABASE -----------------------------

def connect_db():
    conn = sqlite3.connect(DB, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn

def table_columns(conn, table):
    return {row["name"] for row in conn.execute(f"PRAGMA table_info({table})").fetchall()}

def add_column_if_missing(conn, table, column, definition):
    if column not in table_columns(conn, table):
        conn.execute(f"ALTER TABLE {table} ADD COLUMN {column} {definition}")

def init_db():
    conn = connect_db()
    conn.executescript("""CREATE TABLE IF NOT EXISTS policies (id INTEGER PRIMARY KEY AUTOINCREMENT,name TEXT,department TEXT,category TEXT,version TEXT,effective_date TEXT,content TEXT,file_hash TEXT,created_at TEXT);CREATE TABLE IF NOT EXISTS rules (id INTEGER PRIMARY KEY AUTOINCREMENT,policy_id INTEGER,rule_text TEXT,category TEXT,rule_type TEXT,polarity TEXT,condition TEXT,exceptions TEXT,number TEXT,subject TEXT,comparator TEXT,threshold REAL,unit TEXT,confidence REAL);CREATE TABLE IF NOT EXISTS datasets (id INTEGER PRIMARY KEY AUTOINCREMENT,name TEXT,row_count INTEGER,column_count INTEGER,data_json TEXT,created_at TEXT);CREATE TABLE IF NOT EXISTS findings (id INTEGER PRIMARY KEY AUTOINCREMENT,policy_id INTEGER,dataset_id INTEGER,rule_id INTEGER,finding_type TEXT,severity TEXT,description TEXT,evidence TEXT,status TEXT DEFAULT 'Open',created_at TEXT);""")
    migrations = {
        "policies": {
            "name": "TEXT", "department": "TEXT", "category": "TEXT",
            "version": "TEXT", "effective_date": "TEXT", "content": "TEXT",
            "file_hash": "TEXT", "created_at": "TEXT"
        },
        "rules": {
            "policy_id": "INTEGER", "rule_text": "TEXT", "category": "TEXT",
            "rule_type": "TEXT", "polarity": "TEXT", "condition": "TEXT",
            "exceptions": "TEXT", "number": "TEXT", "subject": "TEXT",
            "comparator": "TEXT", "threshold": "REAL", "unit": "TEXT",
            "confidence": "REAL"
        },
        "datasets": {
            "name": "TEXT", "row_count": "INTEGER", "column_count": "INTEGER",
            "data_json": "TEXT", "created_at": "TEXT"
        },
        "findings": {
            "policy_id": "INTEGER", "dataset_id": "INTEGER", "rule_id": "INTEGER",
            "finding_type": "TEXT", "severity": "TEXT", "description": "TEXT",
            "evidence": "TEXT", "status": "TEXT DEFAULT 'Open'", "created_at": "TEXT"
        }
    }
    for table, cols in migrations.items():
        for col, definition in cols.items():
            add_column_if_missing(conn, table, col, definition)
    conn.commit()
    conn.close()

init_db()

def read_table(table):
    conn = connect_db()
    try:
        return pd.read_sql_query(f"SELECT * FROM {table} ORDER BY id", conn)
    finally:

        conn.close()

def db_execute(query, params=()):
    conn = connect_db()
    try:
        cur = conn.execute(query, params)
        conn.commit()
        return cur.lastrowid
    finally:
        conn.close()

def safe_text(value):
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    return str(value).strip()

def json_load_dataframe(raw):
    try:
        if not raw:
            return pd.DataFrame()
        data = json.loads(raw)
        if isinstance(data, list):
            return pd.DataFrame.from_records(data)
        if isinstance(data, dict):
            # Current uploads use records; older exports may use split/columns/index.
            if {"columns", "data"}.issubset(data.keys()):
                return pd.DataFrame(data["data"], columns=data["columns"])
            if {"index", "columns", "data"}.issubset(data.keys()):
                return pd.DataFrame(data["data"], index=data["index"], columns=data["columns"])
            return pd.DataFrame(data)
        return pd.DataFrame()
    except Exception:
        try:
            return pd.read_json(io.StringIO(raw))
        except Exception:
            return pd.DataFrame()

def load_dataset(dataset_id):
    """Load saved dataset records across older and newer database schemas."""
    conn = connect_db()
    try:
        columns = table_columns(conn, "datasets")
        row = conn.execute(
            "SELECT * FROM datasets WHERE id=?",
            (int(dataset_id),)
        ).fetchone()
        if row is None:
            return pd.DataFrame()

        record = dict(row)
        # Try the current field first, then common legacy storage fields.
        for field in (
            "data_json", "data", "content", "dataset_json",
            "records", "csv_data", "file_content"
        ):
            raw = record.get(field)
            if raw is None or (isinstance(raw, str) and not raw.strip()):
                continue
            df = json_load_dataframe(raw)
            if not df.empty:
                return df

        # Some older versions may have stored the serialized rows in a
        # differently named text column. Try remaining text-like fields.
        for field in columns:
            if field in {
                "id", "name", "row_count", "column_count", "created_at"
            }:
                continue
            raw = record.get(field)
            if isinstance(raw, str) and raw.strip():
                df = json_load_dataframe(raw)
                if not df.empty:
                    return df

        return pd.DataFrame()
    finally:
        conn.close()

def load_policy(policy_id):
    conn = connect_db()
    try:
        row = conn.execute(
            "SELECT * FROM policies WHERE id=?",
            (int(policy_id),)
        ).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()

# ----------------------------- DOCUMENT EXTRACTION -----------------------------

def extract_document(uploaded_file):
    name = uploaded_file.name.lower()
    raw = uploaded_file.getvalue()

    if name.endswith(".pdf"):
        doc = fitz.open(stream=raw, filetype="pdf")
        return "\n".join(page.get_text("text") for page in doc).strip()

    if name.endswith(".docx"):
        doc = Document(io.BytesIO(raw))
        paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                paragraphs.append(
                    " | ".join(cell.text.strip() for cell in row.cells)
                )
        return "\n".join(paragraphs).strip()

    if name.endswith(".txt"):
        return raw.decode("utf-8", errors="replace").strip()

    raise ValueError("Upload a PDF, DOCX, or TXT file.")

def normalize_text(text):
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)

    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()

def split_sentences(text):
    text = normalize_text(text)
    chunks = []

    for line in text.splitlines():
        line = line.strip()
        if not line:
            continue

        pieces = re.split(
            r"(?<=[.!?])\s+(?=[A-Z0-9(])",
            line
        )

        chunks.extend(
            p.strip(" •\t")
            for p in pieces
            if p.strip(" •\t")
        )

    return chunks

RULE_INDICATORS = (
    "must", "shall", "required", "should", "may",
    "prohibited", "not allowed", "within", "at least",
    "at most", "maximum", "minimum", "up to",
    "no more than", "not exceed", "subject to",
    "only if", "unless", "except", "before", "after"
)

def categorize_rule(text):
    t = text.lower()

    if any(x in t for x in [
        "receipt", "invoice", "supporting document", "proof"
    ]):
        return "Documentation"

    if any(x in t for x in [
        "approve", "approval", "authoriz"
    ]):
        return "Approval"

    if any(x in t for x in [
        "day", "within", "deadline", "month", "before", "after"
    ]):
        return "Deadlines"

    if any(x in t for x in [
        "reimburse", "expense", "claim", "travel", "meal"
    ]):
        return "Reimbursement"

    return "General"

def extract_threshold(text):
    patterns = [
        (
            r"(?:not\s+to\s+exceed|does?\s+not\s+exceed|no\s+more\s+than|at\s+most|maximum(?:\s+of)?|up\s+to|limit(?:ed)?\s+to)\s*(?:₹|rs\.?|inr)?\s*([\d,]+(?:\.\d+)?)",
            "maximum"
        ),
        (
            r"(?:at\s+least|not\s+less\s+than|minimum(?:\s+of)?|no\s+less\s+than)\s*(?:₹|rs\.?|inr)?\s*([\d,]+(?:\.\d+)?)",
            "minimum"
        ),
        (
            r"(?:₹|rs\.?|inr)\s*([\d,]+(?:\.\d+)?)\s*(?:only)?\s*(?:maximum|maximum limit)",
            "maximum"
        )

    ]

    for pattern, comparator in patterns:
        match = re.search(pattern, text, flags=re.I)

        if match:
            try:
                return (
                    comparator,
                    float(match.group(1).replace(",", "")),
                    "INR"
                )
            except ValueError:
                pass

    return None, None, None

def analyze_rule(text):
    t = text.lower()
    comparator, threshold, unit = extract_threshold(text)

    condition = ""
    condition_match = re.search(
        r"\b(?:only\s+if|provided\s+that|subject\s+to|if|when)\b\s*([^.;]+)",
        text,
        flags=re.I
    )
    if condition_match:
        condition = condition_match.group(0).strip(" ,;:.")

    exception = ""
    # Capture explicit exception wording and parenthetical exception clauses.
    exception_match = re.search(
        r"\b(?:except(?:ion)?|excluding|other\s+than|unless|without\s+prior\s+approval)\b\s*([^.;]+)",
        text,
        flags=re.I
    )
    if exception_match:
        exception = exception_match.group(0).strip(" ,;:.")
    else:
        bracket_match = re.search(r"\(([^()]{2,180})\)", text)
        if bracket_match and re.search(
            r"except|exclude|unless|approval|prior|subject|condition",            bracket_match.group(1), flags=re.I
        ):
            exception = bracket_match.group(0).strip()


    if comparator:
        rule_type = "Numerical"
        confidence = 0.88
    elif condition or exception:
        rule_type = "Conditional"
        confidence = 0.68
    elif any(x in t for x in [
        "must", "shall", "required", "prohibited", "not allowed"
    ]):
        rule_type = "Mandatory"
        confidence = 0.72
    else:
        rule_type = "General"
        confidence = 0.45

    if any(x in t for x in [
        "must not", "shall not", "prohibited", "not allowed"
    ]):
        polarity = "Prohibition"
    elif any(x in t for x in ["must", "shall", "required"]):
        polarity = "Obligation"
    else:
        polarity = "Neutral"

    subject = "Unspecified"
    subject_match = re.match(
        r"^\s*((?:the\s+)?[A-Z][A-Za-z0-9&'’()/ -]{1,70}?)\s+"
        r"(?=(?:must|shall|should|may|is|are|will|can|cannot|must not|shall not)\b)",
        text
    )
    if subject_match:
        subject = subject_match.group(1).strip()

    number_match = re.search(
        r"\b\d+(?:,\d{3})*(?:\.\d+)?\b",
        text
    )
    number = number_match.group(0) if number_match else ""

    return {

        "rule_text": text,
        "category": categorize_rule(text),
        "rule_type": rule_type,
        "polarity": polarity,
        "condition": condition,
        "exceptions": exception,
        "number": number,
        "subject": subject,
        "comparator": comparator or "",
        "threshold": threshold,
        "unit": unit or "",
        "confidence": confidence
    }

def extract_rules(text):
    rules = []
    seen = set()

    for sentence in split_sentences(text):
        if len(sentence) < 12:
            continue

        low = sentence.lower()

        if not any(indicator in low for indicator in RULE_INDICATORS):
            continue

        clean = re.sub(
            r"^[\d.)\-(•\s]+",
            "",
            sentence
        ).strip()

        if len(clean) < 12 or clean.lower() in seen:
            continue

        seen.add(clean.lower())
        rules.append(analyze_rule(clean))

    return rules


def refresh_legacy_policy_rules():
    """Rebuild previously stored candidate rules once using the current extractor."""
    conn = connect_db()
    try:
        conn.execute(
            "CREATE TABLE IF NOT EXISTS policylens_meta (key TEXT PRIMARY KEY, value TEXT)"
        )
        done = conn.execute(
            "SELECT value FROM policylens_meta WHERE key=?",
            ("rule_extraction_refresh_v2",)
        ).fetchone()
        if done:
            return

        policies = conn.execute(
            "SELECT id, content FROM policies WHERE content IS NOT NULL AND TRIM(content) != ''"
        ).fetchall()
        for policy in policies:
            extracted = extract_rules(policy["content"])
            # Never erase an existing rule set if the source cannot produce candidates.
            if not extracted:
                continue
            conn.execute("DELETE FROM rules WHERE policy_id=?", (policy["id"],))
            for rule in extracted:
                conn.execute(
                    """INSERT INTO rules
                       (policy_id, rule_text, category, rule_type, polarity,
                        condition, exceptions, number, subject, comparator,
                        threshold, unit, confidence)
                       VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (
                        policy["id"], rule["rule_text"], rule["category"],
                        rule["rule_type"], rule["polarity"], rule["condition"],
                        rule["exceptions"], rule["number"], rule["subject"],
                        rule["comparator"], rule["threshold"], rule["unit"],
                        rule["confidence"]
                    )
                )
        conn.execute(
            "INSERT OR REPLACE INTO policylens_meta (key, value) VALUES (?, ?)",
            ("rule_extraction_refresh_v2", datetime.now().isoformat(timespec="seconds"))
        )
        conn.commit()
    finally:
        conn.close()


refresh_legacy_policy_rules()

# ----------------------------- VALIDATION / ANALYSIS -----------------------------

def discover_amount_columns(df):
    if df.empty:
        return []

    amount_tokens = (
        "amount", "amt", "cost", "price", "total", "value",
        "claim", "expense", "reimbursement", "fare", "fee"
    )

    found = []

    for col in df.columns:
        name = re.sub(r"[^a-z0-9]+", " ", str(col).lower()).strip()
        numeric = pd.api.types.is_numeric_dtype(df[col])

        name_match = any(
            re.search(rf"\b{re.escape(token)}\b", name)
            for token in amount_tokens
        )

        if name_match and (
            numeric or df[col].dropna().astype(str).str.fullmatch(
                r"\s*[\d,]+(?:\.\d+)?\s*"
            ).all()
        ):
            found.append(col)

    return found

def discover_date_columns(df):
    result = []


    for col in df.columns:
        name = str(col).lower()

        if any(x in name for x in (
            "date", "time", "timestamp", "deadline"
        )):
            result.append(col)

    return result

def numeric_series(series):
    return pd.to_numeric(
        series.astype(str)
        .str.replace(",", "", regex=False)
        .str.replace("₹", "", regex=False),
        errors="coerce"
    )

def applicable_numeric_rules(policy_id):
    rules = read_table("rules")

    if rules.empty:
        return rules

    return rules[
        (rules["policy_id"] == int(policy_id))
        & rules["threshold"].notna()
        & rules["comparator"].isin(["maximum", "minimum"])
    ]

def validate_policy_data(policy_id, dataset_id, amount_column):
    df = load_dataset(dataset_id)
    rules = applicable_numeric_rules(policy_id)
    results = []

    if df.empty or amount_column not in df.columns:
        return pd.DataFrame(), 0

    values = numeric_series(df[amount_column])
    tested = 0

    for _, rule in rules.iterrows():
        category = safe_text(rule.get("category", "")).lower()
        colname = str(amount_column).lower()

        if category == "reimbursement" and not any(
            x in colname
            for x in ("amount", "expense", "claim", "cost", "total", "value")
        ):
            continue

        tested += 1
        threshold = float(rule["threshold"])

        if rule["comparator"] == "maximum":
            mask = values > threshold
        else:
            mask = values < threshold

        for idx in df.index[mask.fillna(False)]:
            results.append({
                "policy_id": int(policy_id),
                "dataset_id": int(dataset_id),
                "rule_id": int(rule["id"]),
                "finding_type": "Numerical threshold",
                "severity": "High",
                "description": (
                    f"Record {idx + 1}: {amount_column} value "
                    f"{values.loc[idx]:g} is outside the policy "
                    f"{rule['comparator']} threshold of {threshold:g}."
                ),
                "evidence": {
                    "row": int(idx) + 1,

                    "column": str(amount_column),
                    "value": float(values.loc[idx]),
                    "comparator": rule["comparator"],
                    "threshold": threshold,
                    "rule_text": rule["rule_text"]
                }
            })

    return pd.DataFrame(results), tested

def validate_multiple_columns(policy_id, dataset_id):
    df = load_dataset(dataset_id)
    amount_cols = discover_amount_columns(df)
    frames = []
    tested = 0

    for col in amount_cols:
        found, n = validate_policy_data(policy_id, dataset_id, col)
        tested += n

        if not found.empty:
            frames.append(found)

    if frames:
        combined = pd.concat(frames, ignore_index=True)
    else:
        combined = pd.DataFrame()

    return combined, tested, amount_cols

def save_findings(results):
    if results is None or results.empty:
        return 0

    conn = connect_db()
    inserted = 0

    for _, row in results.iterrows():
        evidence = row.get("evidence", {})

        if not isinstance(evidence, str):
            evidence = json.dumps(
                evidence,
                sort_keys=True,
                default=str
            )
        else:
            try:
                evidence = json.dumps(
                    json.loads(evidence),
                    sort_keys=True,
                    default=str
                )
            except Exception:
                evidence = json.dumps(
                    {"raw": evidence},
                    sort_keys=True
                )

        exists = conn.execute(
            """SELECT id FROM findings
               WHERE policy_id IS ? AND dataset_id IS ?
                 AND rule_id IS ? AND evidence = ?""",
            (
                row.get("policy_id"),
                row.get("dataset_id"),
                row.get("rule_id"),
                evidence
            )
        ).fetchone()


        if exists:
            continue

        conn.execute(
            """INSERT INTO findings
               (policy_id, dataset_id, rule_id, finding_type, severity,
                description, evidence, status, created_at)
               VALUES (?,?,?,?,?,?,?,?,?)""",
            (
                row.get("policy_id"),
                row.get("dataset_id"),
                row.get("rule_id"),
                row.get("finding_type", "Validation"),
                row.get("severity", "Medium"),
                row.get("description", ""),
                evidence,
                "Open",
                datetime.now().isoformat(timespec="seconds")
            )
        )

        inserted += 1

    conn.commit()
    conn.close()

    return inserted

def findings_frame():
    return read_table("findings")

def compliance_assessment(findings, tested_rules):
    if tested_rules <= 0:
        return None, "Not assessed"

    if findings is None or findings.empty:
        return 100.0, "Low"

    score = max(
        0.0,
        100.0 - min(100.0, len(findings) * 10.0)
    )

    severity = (
        "High"
        if (findings["severity"] == "High").any()
        else "Moderate"
    )

    return score, severity

def find_conflicts():
    rules = read_table("rules")

    if rules.empty or "threshold" not in rules:
        return pd.DataFrame()

    rules = rules[rules["threshold"].notna()].copy()
    conflicts = []

    for i in range(len(rules)):
        a = rules.iloc[i]

        for j in range(i + 1, len(rules)):
            b = rules.iloc[j]

            if a["policy_id"] == b["policy_id"]:
                continue

            same_category = (

                safe_text(a["category"])
                == safe_text(b["category"])
            )

            if not same_category:
                continue

            ca = safe_text(a["comparator"])
            cb = safe_text(b["comparator"])
            ta = float(a["threshold"])
            tb = float(b["threshold"])

            conflict = (
                (ca == cb and ta != tb)
                or (
                    ca == "maximum"
                    and cb == "minimum"
                    and tb > ta
                )
                or (
                    ca == "minimum"
                    and cb == "maximum"
                    and ta > tb
                )
            )

            if conflict:
                conflicts.append({
                    "Policy A Rule": a["rule_text"],
                    "Policy B Rule": b["rule_text"],
                    "Category": a["category"],
                    "Threshold A": ta,
                    "Comparator A": ca,
                    "Threshold B": tb,
                    "Comparator B": cb,
                    "Assessment": "Potential difference requiring human review"
                })

    return pd.DataFrame(conflicts)

def detect_outliers(df):
    report = []

    for col in df.select_dtypes(include="number").columns:
        s = df[col].dropna()

        if len(s) < 4:
            continue

        q1 = s.quantile(.25)
        q3 = s.quantile(.75)
        iqr = q3 - q1

        if iqr == 0:
            continue

        mask = (
            (s < q1 - 1.5 * iqr)
            | (s > q3 + 1.5 * iqr)
        )

        if mask.any():
            report.append({
                "Column": col,
                "Outlier Count": int(mask.sum()),
                "Lower Bound": q1 - 1.5 * iqr,
                "Upper Bound": q3 + 1.5 * iqr
            })

    return pd.DataFrame(report)

def policy_label(row):
    return (
        f"Policy {row['id']} — "

        f"{safe_text(row.get('name')) or 'Untitled policy'}"
    )

def dataset_label(row):
    return (
        f"Dataset {row['id']} — "
        f"{safe_text(row.get('name')) or 'Untitled dataset'}"
    )

def select_policy(label="Select policy"):
    policies = read_table("policies")

    if policies.empty:
        st.info("No policies have been uploaded yet.")
        return None

    labels = {
        policy_label(row): int(row["id"])
        for _, row in policies.iterrows()
    }

    selected = st.selectbox(
        label,
        list(labels.keys()),
        key=label
    )

    return labels[selected]

def select_dataset(label="Select dataset"):
    datasets = read_table("datasets")

    if datasets.empty:
        st.info("No business datasets have been uploaded yet.")
        return None

    labels = {
        dataset_label(row): int(row["id"])
        for _, row in datasets.iterrows()
    }

    selected = st.selectbox(
        label,
        list(labels.keys()),
        key=label
    )

    return labels[selected]

# ----------------------------- SIDEBAR -----------------------------

with st.sidebar:
    st.title("🔍 PolicyLens")
    st.caption("Policy intelligence and evidence screening")
    section = st.selectbox(
        "Workspace",
        list(NAVIGATION_GROUPS.keys()),
        key="navigation_section"
    )
    page = st.radio(
        section,
        NAVIGATION_GROUPS[section],
        label_visibility="collapsed",
        key=f"navigation_page_{section}"
    )
    st.divider()
    st.caption(
        "Numerical screening is not a certified legal or compliance assessment."
    )

# ----------------------------- PAGES -----------------------------

if page == "Dashboard":
    st.title("PolicyLens Dashboard")

    policies, rules, datasets, findings = (
        read_table(x)
        for x in ["policies", "rules", "datasets", "findings"]
    )


    cols = st.columns(4)

    for col, label, value in zip(
        cols,
        ["Policies", "Extracted rules", "Datasets", "Recorded findings"],
        [len(policies), len(rules), len(datasets), len(findings)]
    ):
        col.metric(label, value)

    st.subheader("Recent activity")

    if not policies.empty:
        st.dataframe(
            policies[
                ["id", "name", "department", "version", "created_at"]
            ].tail(5),
            use_container_width=True,
            hide_index=True
        )
    else:
        st.info("Upload a policy in Policy Workspace to begin.")

    st.info(
        "A result of zero findings means no supported breach was detected "
        "by the checks that ran. It does not prove full policy compliance."
    )

elif page == "Policy Workspace":
    st.title("Policy Workspace")
    st.write(
        "Upload a policy document, review extracted rules, and save the policy."
    )

    with st.form("policy_upload_form"):
        uploaded = st.file_uploader(
            "Upload policy (PDF, DOCX, TXT)",
            type=["pdf", "docx", "txt"]
        )

        c1, c2 = st.columns(2)
        name = c1.text_input("Policy name")
        department = c2.text_input("Department")

        c3, c4 = st.columns(2)
        category = c3.selectbox(
            "Policy category",
            [
                "General", "Employee Expenses", "HR",
                "Finance", "Travel", "Procurement", "Other"
            ]
        )
        version = c4.text_input("Version", value="1.0")

        effective_date = st.date_input(
            "Effective date",
            value=date.today()
        )

        submitted = st.form_submit_button("Extract and save policy")

    if submitted:
        if not uploaded:
            st.error("Please upload a policy document.")
        else:
            try:
                content = normalize_text(
                    extract_document(uploaded)
                )

                if not content:
                    st.error(
                        "No readable text was extracted. If this is a scanned "
                        "PDF, OCR is needed before PolicyLens can analyze it."
                    )

                else:
                    file_hash = hashlib.sha256(
                        uploaded.getvalue()
                    ).hexdigest()

                    conn = connect_db()

                    duplicate = conn.execute(
                        "SELECT id FROM policies WHERE file_hash=?",
                        (file_hash,)
                    ).fetchone()

                    if duplicate:
                        st.warning(
                            f"This exact document is already stored as "
                            f"Policy {duplicate['id']}. No duplicate was created."
                        )
                    else:
                        policy_name = (
                            name.strip()
                            or uploaded.name.rsplit(".", 1)[0]
                        )

                        cur = conn.execute(
                            """INSERT INTO policies (name, department, category, version,effective_date, content, file_hash, created_at)VALUES (?,?,?,?,?,?,?,?)""",
                            (
                                policy_name,
                                department,
                                category,
                                version,
                                effective_date.isoformat(),
                                content,
                                file_hash,
                                datetime.now().isoformat(timespec="seconds")
                            )
                        )

                        policy_id = cur.lastrowid
                        extracted = extract_rules(content)

                        for rule in extracted:
                            conn.execute(
                                """INSERT INTO rules (policy_id, rule_text, category, rule_type,polarity, condition, exceptions, number,subject, comparator, threshold, unit, confidence)VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                                (
                                    policy_id,
                                    rule["rule_text"],
                                    rule["category"],
                                    rule["rule_type"],
                                    rule["polarity"],
                                    rule["condition"],
                                    rule["exceptions"],
                                    rule["number"],
                                    rule["subject"],
                                    rule["comparator"],
                                    rule["threshold"],
                                    rule["unit"],
                                    rule["confidence"]
                                )
                            )

                        conn.commit()


                        st.success(
                            f"Policy saved as Policy {policy_id}. "
                            f"Extracted {len(extracted)} candidate rules."
                        )

                        st.session_state["last_uploaded_policy"] = policy_id

                    conn.close()

            except Exception as e:
                st.error(f"Could not process this document: {e}")

    policies = read_table("policies")

    if not policies.empty:
        st.subheader("Stored policy")

        pid = st.selectbox(
            "Preview policy",
            policies["id"].astype(int).tolist(),
            format_func=lambda x: f"Policy {x}"
        )

        record = load_policy(pid)

        if record:
            st.write(
                f"**{record.get('name') or 'Untitled'}** · "
                f"{record.get('department') or 'Department not specified'} · "
                f"Version {record.get('version') or '—'}"
            )

            st.text_area(
                "Document preview",
                record.get("content") or "No document text is stored for this record.",
                height=240,
                disabled=True
            )

            rule_count = len(
                read_table("rules").query("policy_id == @pid")
            )

            st.caption(
                f"{rule_count} candidate rules stored for this policy."
            )

elif page == "Policy Library":
    st.title("Policy Library")

    policies = read_table("policies")

    if policies.empty:
        st.info("No policies saved yet.")
    else:
        display_cols = [
            c for c in [
                "id", "name", "department", "category",
                "version", "effective_date"
            ]
            if c in policies.columns
        ]

        st.dataframe(
            policies[display_cols],
            use_container_width=True,
            hide_index=True
        )

        pid = st.selectbox(
            "Choose Policy",
            policies["id"].astype(int).tolist(),
            format_func=lambda x: f"Policy {x}"

        )

        record = load_policy(pid)

        if record is None:
            st.error(
                "The selected policy record could not be retrieved from the database."
            )
        else:
            st.subheader(record.get("name") or f"Policy {pid}")

            st.write(
                f"Department: {record.get('department') or 'Not specified'} · "
                f"Category: {record.get('category') or 'Not specified'} · "
                f"Version: {record.get('version') or 'Not specified'}"
            )

            content = record.get("content") or ""

            if content:
                st.text_area(
                    "Policy document",
                    content,
                    height=260,
                    disabled=True
                )
            else:
                st.warning(
                    "This policy record exists, but its document text is empty. "
                    "Re-uploading the source document may be necessary."
                )

elif page == "Rule Explorer":
    st.title("Rule Explorer")

    rules = read_table("rules")

    if rules.empty:
        st.info(
            "No rules extracted yet. Upload a policy in Policy Workspace."
        )
    else:
        categories = ["All"] + sorted(
            rules["category"].fillna("General").unique().tolist()
        )

        category_filter = st.selectbox(
            "Filter by category",
            categories
        )

        view = (
            rules
            if category_filter == "All"
            else rules[rules["category"] == category_filter]
        )

        st.dataframe(
            view[
                [
                    "id", "policy_id", "category",
                    "rule_type", "rule_text", "confidence"
                ]
            ],
            use_container_width=True,
            hide_index=True
        )

        rid = st.selectbox(
            "Select a rule",
            view["id"].astype(int).tolist(),
            format_func=lambda x: f"Rule {x}"
        )


        rule = view[view["id"] == rid].iloc[0]

        st.subheader(f"Rule {rid} details")
        st.write(rule["rule_text"])

        detail_cols = st.columns(3)

        detail_cols[0].metric(
            "Type",
            safe_text(rule["rule_type"]) or "Unclassified"
        )

        detail_cols[1].metric(
            "Category",
            safe_text(rule["category"]) or "General"
        )

        detail_cols[2].metric(
            "Extraction confidence",
            f"{float(rule['confidence'] or 0):.0%}"
        )

        st.write(
            "**Condition:**",
            safe_text(rule["condition"]) or "Not detected"
        )

        st.write(
            "**Exception:**",
            safe_text(rule["exceptions"]) or "Not detected"
        )

        st.write(
            "**Subject:**",
            safe_text(rule["subject"]) or "Not identified"
        )

        st.write(
            "**Numerical rule:**",
            (
                f"{rule['comparator']} {rule['threshold']} {rule['unit']}"
                if pd.notna(rule["threshold"])
                else "No supported numerical threshold extracted."
            )
        )

        st.caption(
            "Confidence is a heuristic extraction indicator, not a calibrated "
            "probability. Always verify the extracted wording against the source policy."
        )

elif page == "Conflict Review":
    st.title("Conflict Review")

    conflicts = find_conflicts()

    if conflicts.empty:
        st.info(
            "No potential numerical threshold conflicts were identified "
            "by the current comparison. Non-numerical or contextual conflicts "
            "are not automatically assessed."
        )
    else:
        st.warning(
            f"{len(conflicts)} potential numerical differences require human review."
        )

        st.dataframe(
            conflicts,
            use_container_width=True,
            hide_index=True
        )

        st.download_button(

            "Download conflict review CSV",
            conflicts.to_csv(index=False),
            "policylens_conflict_review.csv",
            "text/csv"
        )

elif page == "Business Data":
    st.title("Business Data")

    st.write(
        "Upload a CSV or Excel file. The dataset is stored in the PolicyLens SQLite database."
    )

    with st.form("dataset_upload_form"):
        dataset_file = st.file_uploader(
            "Upload business data",
            type=["csv", "xlsx", "xls"]
        )

        dataset_name = st.text_input("Dataset name")
        save_dataset = st.form_submit_button("Upload Data")

    if save_dataset:
        if not dataset_file:
            st.error("Choose a CSV or Excel file first.")
        else:
            try:
                if dataset_file.name.lower().endswith(".csv"):
                    df = pd.read_csv(dataset_file)
                else:
                    df = pd.read_excel(dataset_file)

                df.columns = [str(c).strip() for c in df.columns]

                if df.empty:
                    st.error("The uploaded dataset has no records.")
                else:
                    payload = df.to_json(
                        orient="records",
                        date_format="iso"
                    )

                    db_execute(
                        """INSERT INTO datasets (name, row_count, column_count, data_json, created_at)VALUES (?,?,?,?,?)""",
                        (
                            dataset_name.strip() or dataset_file.name,
                            len(df),
                            len(df.columns),
                            payload,
                            datetime.now().isoformat(timespec="seconds")
                        )
                    )

                    st.success("Dataset saved successfully!")
                    st.dataframe(
                        df.head(20),
                        use_container_width=True
                    )

            except Exception as e:
                st.error(f"Could not read this dataset: {e}")

    datasets = read_table("datasets")

    if not datasets.empty:
        st.subheader("Saved datasets")

        st.dataframe(
            datasets[

                ["id", "name", "row_count", "column_count", "created_at"]
            ],
            use_container_width=True,
            hide_index=True
        )

        did = st.selectbox(
            "Preview saved dataset",
            datasets["id"].astype(int).tolist(),
            format_func=lambda x: f"Dataset {x}"
        )

        df = load_dataset(did)

        if df.empty:
            st.warning(
                "This dataset record exists, but its stored data could not be read."
            )
        else:
            st.dataframe(
                df.head(30),
                use_container_width=True
            )

elif page == "Data Intelligence":
    st.title("Data Intelligence")

    did = select_dataset("Select dataset for data intelligence")

    if did:
        df = load_dataset(did)

        if df.empty:
            st.warning(
                "The selected dataset is empty or could not be read."
            )
        else:
            a, b, c = st.columns(3)

            a.metric("Rows", len(df))
            b.metric("Columns", len(df.columns))
            c.metric(
                "Missing cells",
                int(df.isna().sum().sum())
            )

            st.subheader("Column profile")

            profile = pd.DataFrame({
                "Column": df.columns,
                "Data type": [str(df[c].dtype) for c in df.columns],
                "Missing values": [
                    int(df[c].isna().sum())
                    for c in df.columns
                ],
                "Unique values": [
                    int(df[c].nunique(dropna=True))
                    for c in df.columns
                ]
            })

            st.dataframe(
                profile,
                use_container_width=True,
                hide_index=True
            )

            st.subheader("Duplicate records")
            st.metric(
                "Duplicate rows",
                int(df.duplicated().sum())
            )

            st.subheader("Numerical outlier screening")


            outliers = detect_outliers(df)

            if outliers.empty:
                st.info(
                    "No statistical outliers identified by the IQR screening "
                    "method in numeric columns with enough observations."
                )
            else:
                st.dataframe(
                    outliers,
                    use_container_width=True,
                    hide_index=True
                )

            st.caption(
                "Statistical outliers are review flags, not proof of policy violations."
            )

elif page == "Policy Validation":
    st.title("Policy Validation")

    st.warning(
        "This module checks supported numerical maximum/minimum thresholds only. "
        "It does not validate every policy clause, approval, receipt, exception, "
        "eligibility condition, or deadline."
    )

    pid = select_policy("Select policy")
    did = select_dataset("Select dataset")

    if pid and did:
        df = load_dataset(did)

        if df.empty:
            st.error("The selected dataset could not be loaded.")
        else:
            candidates = discover_amount_columns(df)

            numeric_cols = [
                c for c in df.columns
                if pd.api.types.is_numeric_dtype(df[c])
            ]

            options = list(dict.fromkeys(candidates + numeric_cols))

            if not options:
                st.warning(
                    "No numeric amount-like columns were detected in this dataset."
                )
            else:
                amount_col = st.selectbox(
                    "Select Amount Column",
                    options
                )

                if st.button("Run Policy Validation"):
                    results, tested = validate_policy_data(
                        pid,
                        did,
                        amount_col
                    )

                    st.session_state["policy_validation_results"] = results
                    st.session_state["policy_validation_tested"] = tested

                    if tested == 0:
                        st.warning(
                            "Not assessed: no supported numerical rule "
                            "was matched to this column."
                        )

                    elif results.empty:
                        st.success(

                            f"No breaches detected across {tested} supported "
                            "numerical rule check(s). This is not full policy compliance."
                        )

                    else:
                        st.error(
                            f"{len(results)} potential numerical finding(s) detected."
                        )

                        st.dataframe(
                            results.drop(columns=["evidence"]),
                            use_container_width=True,
                            hide_index=True
                        )

                        if st.button("Save findings from this validation"):
                            saved = save_findings(results)

                            st.success(
                                f"{saved} new finding(s) saved. "
                                f"{len(results)-saved} duplicate finding(s) "
                                "were already recorded."
                            )

elif page == "Advanced Validation":
    st.title("Advanced Validation")

    st.warning(
        "Advanced Validation performs supported numerical threshold screening "
        "across eligible amount-like columns. It does not establish full "
        "legal or policy compliance."
    )

    pid = select_policy("Select policy for advanced validation")
    did = select_dataset("Select dataset for advanced validation")

    if pid and did:
        df = load_dataset(did)

        if df.empty:
            st.error("The selected dataset could not be loaded.")
        else:
            st.write(
                f"Dataset information: **{len(df)} rows · {len(df.columns)} columns**"
            )

            amount_cols = discover_amount_columns(df)
            date_cols = discover_date_columns(df)

            st.write(
                "**Detected amount columns:**",
                ", ".join(map(str, amount_cols))
                if amount_cols else "None"
            )

            st.write(
                "**Detected date columns:**",
                ", ".join(map(str, date_cols))
                if date_cols else "None"
            )

            if st.button("Run Advanced Validation"):
                results, tested, checked_cols = validate_multiple_columns(
                    pid,
                    did
                )

                score, risk = compliance_assessment(
                    results,
                    tested
                )

                st.session_state["advanced_results"] = results
                st.session_state["advanced_tested"] = tested

                st.session_state["advanced_policy_id"] = pid
                st.session_state["advanced_dataset_id"] = did

                st.metric(
                    "Supported rule checks performed",
                    tested
                )

                if score is None:
                    st.metric("Compliance score", "Not assessed")
                    st.metric(
                        "Potential risk level",
                        "Insufficient evidence"
                    )

                    st.warning(
                        "No supported numerical threshold checks were performed. "
                        "A 100% score would be misleading, so no compliance score "
                        "is calculated."
                    )
                else:
                    st.metric(
                        "Preliminary screening score",
                        f"{score:.0f}%"
                    )

                    st.metric(
                        "Potential risk level",
                        risk
                    )

                if results.empty:
                    if tested:
                        st.success(
                            "No potential numerical breaches detected "
                            "by the supported checks that ran."
                        )
                    else:
                        st.success(
                            "No numerical findings can be reported because "
                            "no eligible rule checks ran."
                        )
                else:
                    st.error(
                        f"{len(results)} potential finding(s) detected."
                    )

                    st.dataframe(
                        results.drop(columns=["evidence"]),
                        use_container_width=True,
                        hide_index=True
                    )

            if (
                "advanced_results" in st.session_state
                and st.session_state.get("advanced_policy_id") == pid
                and st.session_state.get("advanced_dataset_id") == did
            ):
                results = st.session_state["advanced_results"]

                if st.button("Save to History"):
                    if results.empty:
                        st.info(
                            "Nothing was saved: this run generated zero findings. "
                            "Findings History will remain unchanged."
                        )
                    else:
                        saved = save_findings(results)

                        st.success(
                            f"{saved} new finding(s) saved to history. "
                            f"{len(results)-saved} duplicate(s) were already recorded."
                        )


elif page == "Findings History":
    st.title("Findings History")

    findings = findings_frame()

    if findings.empty:
        st.info(
            "No findings recorded yet. A validation run only creates history "
            "entries when it generates actual findings and you save them."
        )
    else:
        st.metric("Recorded findings", len(findings))

        st.dataframe(
            findings[
                [
                    "id", "policy_id", "dataset_id", "rule_id",
                    "finding_type", "severity", "description",
                    "status", "created_at"
                ]
            ],
            use_container_width=True,
            hide_index=True
        )

        fid = st.selectbox(
            "Select finding",
            findings["id"].astype(int).tolist()
        )

        selected = findings[
            findings["id"] == fid
        ].iloc[0]

        st.write("**Evidence**")

        try:
            st.json(
                json.loads(selected["evidence"] or "{}")
            )
        except Exception:
            st.code(
                safe_text(selected["evidence"])
            )

        statuses = ["Open", "Under Review", "Resolved"]

        current_status = (
            selected["status"]
            if selected["status"] in statuses
            else "Open"
        )

        new_status = st.selectbox(
            "Update status",
            statuses,
            index=statuses.index(current_status)
        )

        if st.button("Save status"):
            db_execute(
                "UPDATE findings SET status=? WHERE id=?",
                (new_status, int(fid))
            )

            st.success("Finding status updated.")
            st.rerun()

        st.download_button(
            "Download findings CSV",
            findings.to_csv(index=False),
            "policylens_findings_history.csv",
            "text/csv"
        )


elif page == "Policy Failure Intelligence":
    st.title("Policy Failure Intelligence")

    findings = findings_frame()

    if findings.empty:
        st.info(
            "No historical findings are available yet. Save actual findings "
            "from a validation run to build historical evidence."
        )
    else:
        counts = (
            findings.groupby(
                ["finding_type", "severity"],
                dropna=False
            )
            .size()
            .reset_index(name="Count")
        )

        st.subheader("Finding patterns")

        st.dataframe(
            counts,
            use_container_width=True,
            hide_index=True
        )

        st.subheader("Status distribution")

        st.bar_chart(
            findings["status"].fillna("Open").value_counts()
        )

        st.subheader("Repeated policy/rule references")

        repeated = (
            findings.groupby(
                ["policy_id", "rule_id"],
                dropna=False
            )
            .size()
            .reset_index(name="Occurrences")
            .sort_values("Occurrences", ascending=False)
        )

        st.dataframe(
            repeated,
            use_container_width=True,
            hide_index=True
        )

        st.caption(
            "Historical patterns describe saved screening findings; "
            "they do not independently prove root cause or policy failure."
        )

elif page == "Cross-Policy & Business Data Intelligence":
    st.title("Cross-Policy & Business Data Intelligence")

    policies = read_table("policies")
    datasets = read_table("datasets")

    if policies.empty:
        st.info("Upload at least one policy first.")

    elif datasets.empty:
        st.info("Upload a business dataset first.")

    else:
        st.subheader("Cross-policy numerical differences")

        conflicts = find_conflicts()


        if conflicts.empty:
            st.info(
                "No matching numerical threshold differences were identified "
                "by the current rule comparison."
            )
        else:
            st.dataframe(
                conflicts,
                use_container_width=True,
                hide_index=True
            )

        st.subheader("Rules against business records")

        did = select_dataset("Select business dataset")

        if did and st.button("Analyze all policies against dataset"):
            summaries = []

            for pid in policies["id"].astype(int).tolist():
                results, tested, cols = validate_multiple_columns(
                    pid,
                    did
                )

                summaries.append({
                    "Policy ID": pid,
                    "Supported checks": tested,
                    "Potential breaches": len(results),
                    "Amount columns considered": ", ".join(map(str, cols))
                })

            summary = pd.DataFrame(summaries)

            st.dataframe(
                summary,
                use_container_width=True,
                hide_index=True
            )

            total_checks = int(
                summary["Supported checks"].sum()
            )

            total_findings = int(
                summary["Potential breaches"].sum()
            )

            if total_checks == 0:
                st.warning(
                    "Not assessed: no supported numerical rule checks "
                    "were matched to eligible amount columns."
                )

            elif total_findings == 0:
                st.success(
                    "No potential numerical threshold breaches were "
                    "detected by the supported checks."
                )

            else:
                st.warning(
                    f"{total_findings} potential numerical breach(es) found "
                    "across the policies. Run individual validation to inspect "
                    "evidence and save findings."
                )

            st.caption(
                "This comparison does not automatically map every rule "
                "to a business process. Results require human review."
            )

elif page == "Policy Change Impact Simulator":

    st.title("Policy Change Impact Simulator")

    pid = select_policy("Select policy to simulate")

    if pid:
        rules = applicable_numeric_rules(pid)

        if rules.empty:
            st.warning(
                "No supported numerical policy threshold was extracted "
                "from this policy. The simulator cannot invent a threshold; "
                "review the source document or extraction results."
            )
        else:
            rid = st.selectbox(
                "Choose numerical rule",
                rules["id"].astype(int).tolist(),
                format_func=lambda x: (
                    f"Rule {x}: "
                    f"{rules[rules['id']==x].iloc[0]['rule_text'][:90]}"
                )
            )

            rule = rules[
                rules["id"] == rid
            ].iloc[0]

            st.write(
                "Current rule:",
                rule["rule_text"]
            )

            st.write(
                f"Current threshold: **{rule['comparator']} "
                f"{rule['threshold']} {rule['unit']}**"
            )

            new_threshold = st.number_input(
                "Proposed threshold",
                min_value=0.0,
                value=float(rule["threshold"]),
                step=100.0
            )

            did = select_dataset(
                "Select dataset for impact estimate"
            )

            if did:
                df = load_dataset(did)
                cols = discover_amount_columns(df)

                if not cols:
                    st.warning(
                        "No eligible amount columns were found."
                    )
                else:
                    col = st.selectbox(
                        "Choose matching amount column",
                        cols,
                        key="sim_col"
                    )

                    if st.button("Simulate policy change"):
                        values = numeric_series(
                            df[col]
                        ).dropna()

                        if rule["comparator"] == "maximum":
                            old_count = int(
                                (values > float(rule["threshold"])).sum()
                            )
                            new_count = int(
                                (values > new_threshold).sum()

                            )
                        else:
                            old_count = int(
                                (values < float(rule["threshold"])).sum()
                            )
                            new_count = int(
                                (values < new_threshold).sum()
                            )

                        st.metric(
                            "Records potentially outside current threshold",
                            old_count
                        )

                        st.metric(
                            "Records potentially outside proposed threshold",
                            new_count
                        )

                        st.write(
                            f"Estimated change in flagged records: "
                            f"**{new_count-old_count:+d}**"
                        )

                        st.caption(
                            "This is a numerical what-if estimate only. "
                            "It does not assess operational, legal, or behavioral effects."
                        )

elif page == "AI Insights & Recommendations":
    st.title("AI Insights & Recommendations")

    policies = read_table("policies")
    datasets = read_table("datasets")
    findings = findings_frame()

    open_count = (
        int((findings["status"] == "Open").sum())
        if not findings.empty else 0
    )

    review_count = (
        int((findings["status"] == "Under Review").sum())
        if not findings.empty else 0
    )

    resolved_count = (
        int((findings["status"] == "Resolved").sum())
        if not findings.empty else 0
    )

    cols = st.columns(4)

    for col, label, value in zip(
        cols,
        ["Total findings", "Open", "Under review", "Resolved"],
        [len(findings), open_count, review_count, resolved_count]
    ):
        col.metric(label, value)

    st.write(
        f"Policies: **{len(policies)}** · Datasets: **{len(datasets)}**"
    )

    if findings.empty:
        st.info(
            "No evidence-backed recommendations are available because "
            "no findings have been recorded."
        )
    else:
        high = findings[
            findings["severity"].str.lower().isin(
                ["high", "critical"]
            )

        ]

        if not high.empty:
            st.warning(
                f"{len(high)} high/critical screening finding(s) require review."
            )

        st.subheader("Suggested review actions")

        st.markdown(
            "- Review each open finding against the original policy wording "
            "and source business record.\n"
            "- Confirm whether any stated exception or approval applies.\n"
            "- Record the decision and update the finding status.\n"
            "- Investigate repeated findings before changing policy or process."
        )

    st.caption(
        "PolicyLens currently generates deterministic, evidence-based summaries. "
        "It does not call a generative AI model or provide certified compliance advice."
    )

elif page == "Reports":
    st.title("Reports")

    policies, rules, datasets, findings = (
        read_table(x)
        for x in ["policies", "rules", "datasets", "findings"]
    )

    conflicts = find_conflicts()

    c1, c2, c3, c4 = st.columns(4)

    c1.metric("Policies", len(policies))
    c2.metric("Rules", len(rules))
    c3.metric("Datasets", len(datasets))
    c4.metric("Findings", len(findings))

    st.subheader("Policy Register")

    if policies.empty:
        st.info("No policy register is available.")
    else:
        st.dataframe(
            policies[
                [
                    c for c in [
                        "id", "name", "department",
                        "category", "version", "effective_date"
                    ]
                    if c in policies.columns
                ]
            ],
            use_container_width=True,
            hide_index=True
        )

        st.download_button(
            "Download Policy Register",
            policies.to_csv(index=False),
            "policylens_policy_register.csv",
            "text/csv"
        )

    st.subheader("Rule Register")

    if rules.empty:
        st.info("No rule register is available.")
    else:
        st.dataframe(
            rules,
            use_container_width=True,
            hide_index=True

        )

        st.download_button(
            "Download Rule Register",
            rules.to_csv(index=False),
            "policylens_rule_register.csv",
            "text/csv"
        )

    st.subheader("Conflict Review")

    if conflicts.empty:
        st.info("No potential numerical conflict report is available.")
    else:
        st.dataframe(
            conflicts,
            use_container_width=True,
            hide_index=True
        )

        st.download_button(
            "Download Conflict Report",
            conflicts.to_csv(index=False),
            "policylens_conflict_report.csv",
            "text/csv"
        )

    st.subheader("Findings History")

    if findings.empty:
        st.info("No findings history is available.")
    else:
        st.dataframe(
            findings,
            use_container_width=True,
            hide_index=True
        )

        st.download_button(
            "Download Findings Report",
            findings.to_csv(index=False),
            "policylens_findings_report.csv",
            "text/csv"
        )

st.sidebar.caption("PolicyLens · Preliminary policy screening") 
