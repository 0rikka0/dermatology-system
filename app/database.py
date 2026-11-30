# -*- coding: utf-8 -*-
"""
Dermatology Pathology Reporting System - SQLite Database Module
Supports patient registration, report making state, reviews, and archiving.
"""
import os
import sqlite3
import json
import re
from datetime import datetime

CREATE_TABLE_SQL = """
CREATE TABLE IF NOT EXISTS patients (
    pathology_no TEXT PRIMARY KEY,
    prefix TEXT DEFAULT '',
    name TEXT NOT NULL,
    gender TEXT,
    age TEXT,
    inpatient_no TEXT DEFAULT '',
    outpatient_no TEXT DEFAULT '',
    referring_doctor TEXT DEFAULT '',
    clinical_diagnosis TEXT DEFAULT '',
    image_count INTEGER DEFAULT 1,
    biopsy_sites TEXT DEFAULT '[]',
    medical_history TEXT DEFAULT '',
    submission_date TEXT DEFAULT '',
    submission_date_raw TEXT DEFAULT '',
    report_date TEXT DEFAULT '',
    report_date_raw TEXT DEFAULT '',
    report_doctor TEXT DEFAULT '',
    review_doctor TEXT DEFAULT '',
    word_path TEXT DEFAULT '',
    photo_dir TEXT DEFAULT '',
    pathology_diag TEXT DEFAULT '',
    microscopic_desc TEXT DEFAULT '',
    selected_images TEXT DEFAULT '[]',
    final_report_path TEXT DEFAULT '',
    is_pending_review INTEGER DEFAULT 0,
    is_needs_ihc INTEGER DEFAULT 0,
    is_needs_recut INTEGER DEFAULT 0,
    send_unit TEXT DEFAULT '本院',
    department TEXT DEFAULT '皮肤科',
    review_status TEXT DEFAULT '未审核',
    archived INTEGER DEFAULT 0,
    archive_dir TEXT DEFAULT '',
    clinical_photo_dir TEXT DEFAULT '',
    doc_sync_meta TEXT DEFAULT '{}',
    review_completed_date TEXT DEFAULT '',
    review_completed_date_raw TEXT DEFAULT '',
    approved_from_status TEXT DEFAULT '',
    created_at TEXT DEFAULT '',
    updated_at TEXT DEFAULT ''
);
"""

CREATE_INDEX_SQL = """
CREATE INDEX IF NOT EXISTS idx_patients_name ON patients(name);
CREATE INDEX IF NOT EXISTS idx_patients_inpatient ON patients(inpatient_no);
CREATE INDEX IF NOT EXISTS idx_patients_outpatient ON patients(outpatient_no);
CREATE INDEX IF NOT EXISTS idx_patients_created ON patients(created_at);
CREATE INDEX IF NOT EXISTS idx_patients_rep_date ON patients(report_date_raw);
CREATE INDEX IF NOT EXISTS idx_patients_review ON patients(review_status);
CREATE INDEX IF NOT EXISTS idx_patients_archived ON patients(archived);
CREATE INDEX IF NOT EXISTS idx_patients_rev_comp_date ON patients(review_completed_date_raw);
"""

CREATE_IHC_TABLE_SQL = """
CREATE TABLE IF NOT EXISTS ihc_reports (
    pathology_no TEXT PRIMARY KEY,
    ihc_created INTEGER DEFAULT 0,
    ihc_saved INTEGER DEFAULT 0,
    ihc_dir TEXT DEFAULT '',
    ihc_doc_path TEXT DEFAULT '',
    ihc_photo_dir TEXT DEFAULT '',
    source_archive_path TEXT DEFAULT '',
    source_archive_filename TEXT DEFAULT '',
    report_doctor TEXT DEFAULT '',
    review_doctor TEXT DEFAULT '',
    report_date TEXT DEFAULT '',
    report_date_raw TEXT DEFAULT '',
    ihc_created_date TEXT DEFAULT '',
    ihc_created_date_raw TEXT DEFAULT '',
    microscopic_desc TEXT DEFAULT '',
    pathology_diag TEXT DEFAULT '',
    selected_images TEXT DEFAULT '[]',
    image_count INTEGER DEFAULT 1,
    biopsy_sites TEXT DEFAULT '[]',
    archived INTEGER DEFAULT 0,
    archive_file TEXT DEFAULT '',
    doc_sync_meta TEXT DEFAULT '{}',
    created_at TEXT DEFAULT '',
    updated_at TEXT DEFAULT ''
);
"""

CREATE_IHC_INDEX_SQL = """
CREATE INDEX IF NOT EXISTS idx_ihc_rep_date ON ihc_reports(report_date_raw);
CREATE INDEX IF NOT EXISTS idx_ihc_created_date ON ihc_reports(ihc_created_date_raw);
CREATE INDEX IF NOT EXISTS idx_ihc_archived ON ihc_reports(archived);
"""

def get_connection(db_path, timeout=15.0):
    """Get SQLite database connection with row factory and busy timeout."""
    os.makedirs(os.path.dirname(db_path), exist_ok=True)
    conn = sqlite3.connect(db_path, timeout=timeout)
    conn.row_factory = sqlite3.Row
    try:
        conn.execute("PRAGMA busy_timeout = 15000;")
    except Exception:
        pass
    return conn

def backup_database(db_path, reason="daily", max_backups=20):
    """
    Create a hot SQLite snapshot inside 工作目录/数据库/backups/ using sqlite3.Connection.backup()
    (safe under WAL mode) and rotate older snapshots beyond max_backups using safe_delete_path().
    - reason == 'daily': creates pathology_YYYYMMDD.db once per calendar day if missing.
    - other reasons (e.g. 'pre_delete_<no>'): creates timestamped pathology_YYYYMMDD_HHMMSS_<reason>.db.
    """
    if not db_path or not os.path.exists(db_path) or os.path.getsize(db_path) == 0:
        return None

    from app.path_manager import safe_delete_path, sanitize_filename, RecycleBinFailedError

    db_dir = os.path.dirname(os.path.abspath(db_path))
    backup_dir = os.path.join(db_dir, "backups")
    os.makedirs(backup_dir, exist_ok=True)

    now = datetime.now()
    date_str = now.strftime("%Y%m%d")
    if reason == "daily":
        backup_path = os.path.join(backup_dir, f"pathology_{date_str}.db")
        if os.path.exists(backup_path):
            return backup_path
    else:
        ts_str = now.strftime("%Y%m%d_%H%M%S")
        safe_reason = sanitize_filename(reason or "snapshot").replace(" ", "_")[:48]
        backup_path = os.path.join(backup_dir, f"pathology_{ts_str}_{safe_reason}.db")
        idx = 1
        while os.path.exists(backup_path):
            backup_path = os.path.join(backup_dir, f"pathology_{ts_str}_{safe_reason}_{idx}.db")
            idx += 1

    src_conn = None
    dst_conn = None
    try:
        src_conn = sqlite3.connect(db_path, timeout=15.0)
        dst_conn = sqlite3.connect(backup_path, timeout=15.0)
        src_conn.backup(dst_conn)
    finally:
        if dst_conn is not None:
            dst_conn.close()
        if src_conn is not None:
            src_conn.close()

    # Rotate older backups beyond max_backups via Windows Recycle Bin (no silent permanent delete)
    if max_backups and max_backups > 0:
        try:
            candidates = [
                os.path.join(backup_dir, fn)
                for fn in os.listdir(backup_dir)
                if fn.startswith("pathology_") and fn.endswith(".db")
            ]
            candidates.sort(key=lambda p: (os.stat(p).st_mtime_ns, os.path.basename(p)), reverse=True)
            for old_bk in candidates[max_backups:]:
                if os.path.normcase(os.path.abspath(old_bk)) == os.path.normcase(os.path.abspath(backup_path)):
                    continue
                try:
                    safe_delete_path(old_bk)
                except RecycleBinFailedError as rbe:
                    print(f"[DB Backup] 过期备份无法移入回收站，已保留以避免静默永久删除: {rbe}")
        except Exception as e:
            print(f"[DB Backup] 轮转清理过期备份提示: {e}")

    return backup_path


def init_db(db_path):
    """Initialize database tables, indexes and migrate new columns."""
    # Capture daily first-launch hot snapshot of existing database before migrations
    if db_path and os.path.exists(db_path) and os.path.getsize(db_path) > 0:
        try:
            backup_database(db_path, reason="daily", max_backups=20)
        except Exception as e:
            print(f"[DB Backup] 每日首次启动数据库备份提示: {e}")

    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        try:
            cursor.execute("PRAGMA journal_mode = WAL;")
            cursor.execute("PRAGMA synchronous = NORMAL;")
        except Exception:
            pass
        cursor.execute(CREATE_TABLE_SQL)
        cursor.execute(CREATE_IHC_TABLE_SQL)
        
        # Check and migrate columns before creating indexes on newly added columns
        cursor.execute("PRAGMA table_info(patients)")
        existing_cols = {row["name"] for row in cursor.fetchall()}
        
        new_columns = [
            ("pathology_diag", "TEXT DEFAULT ''"),
            ("microscopic_desc", "TEXT DEFAULT ''"),
            ("selected_images", "TEXT DEFAULT '[]'"),
            ("final_report_path", "TEXT DEFAULT ''"),
            ("is_pending_review", "INTEGER DEFAULT 0"),
            ("is_needs_ihc", "INTEGER DEFAULT 0"),
            ("is_needs_recut", "INTEGER DEFAULT 0"),
            ("send_unit", "TEXT DEFAULT '本院'"),
            ("department", "TEXT DEFAULT '皮肤科'"),
            ("review_status", "TEXT DEFAULT '未审核'"),
            ("archived", "INTEGER DEFAULT 0"),
            ("archive_dir", "TEXT DEFAULT ''"),
            ("clinical_photo_dir", "TEXT DEFAULT ''"),
            ("doc_sync_meta", "TEXT DEFAULT '{}'"),
            ("review_completed_date", "TEXT DEFAULT ''"),
            ("review_completed_date_raw", "TEXT DEFAULT ''"),
            ("approved_from_status", "TEXT DEFAULT ''")
        ]
        
        for col_name, col_type in new_columns:
            if col_name not in existing_cols:
                cursor.execute(f"ALTER TABLE patients ADD COLUMN {col_name} {col_type}")

        # Fix historical records stuck with review_status='完成审核' while is_needs_recut/is_pending_review remained 1
        cursor.execute("""
            UPDATE patients
            SET approved_from_status = CASE
                    WHEN COALESCE(approved_from_status, '') != '' THEN approved_from_status
                    WHEN is_pending_review = 1 AND is_needs_recut = 1 THEN '待审核/重切'
                    WHEN is_needs_recut = 1 THEN '重切'
                    WHEN is_pending_review = 1 THEN '待审核'
                    ELSE ''
                END,
                is_pending_review = 0,
                is_needs_recut = 0
            WHERE review_status = '完成审核' AND (is_pending_review = 1 OR is_needs_recut = 1)
        """)

        cursor.execute("PRAGMA table_info(ihc_reports)")
        ihc_cols = {row["name"] for row in cursor.fetchall()}
        for col_name, col_type in [
            ("ihc_saved", "INTEGER DEFAULT 0"),
            ("doc_sync_meta", "TEXT DEFAULT '{}'"),
            ("ihc_created_date", "TEXT DEFAULT ''"),
            ("ihc_created_date_raw", "TEXT DEFAULT ''")
        ]:
            if col_name not in ihc_cols:
                cursor.execute(f"ALTER TABLE ihc_reports ADD COLUMN {col_name} {col_type}")
                if col_name == "ihc_saved":
                    # Backfill previously saved/archived/revoked IHC records cleanly on legacy upgrade
                    cursor.execute("""
                        UPDATE ihc_reports
                        SET ihc_saved = 1
                        WHERE archived IN (1, 2)
                           OR (ihc_created = 1 AND COALESCE(updated_at, '') != '' AND updated_at != created_at)
                    """)

        conn.commit()
        cursor.executescript(CREATE_INDEX_SQL)
        cursor.executescript(CREATE_IHC_INDEX_SQL)
        conn.commit()

def build_review_status(is_pending=False, is_ihc=False, is_recut=False, fallback="未审核"):
    """Build combined review_status string from special flags."""
    parts = []
    if is_pending:
        parts.append("待审核")
    if is_ihc:
        parts.append("免疫组化")
    if is_recut:
        parts.append("重切")
    return "/".join(parts) if parts else fallback

def patient_row_to_dict(row):
    """Convert SQLite row to dictionary, parsing JSON fields."""
    if not row:
        return None
    d = dict(row)
    if isinstance(d.get("biopsy_sites"), str):
        try:
            d["biopsy_sites"] = json.loads(d["biopsy_sites"])
        except Exception:
            d["biopsy_sites"] = [d["biopsy_sites"]]
            
    if isinstance(d.get("selected_images"), str):
        try:
            d["selected_images"] = json.loads(d["selected_images"])
        except Exception:
            d["selected_images"] = []

    if isinstance(d.get("doc_sync_meta"), str):
        try:
            parsed_meta = json.loads(d["doc_sync_meta"])
            d["doc_sync_meta"] = parsed_meta if isinstance(parsed_meta, dict) else {}
        except Exception:
            d["doc_sync_meta"] = {}
    elif d.get("doc_sync_meta") is None:
        d["doc_sync_meta"] = {}
    return d

def get_patient(db_path, pathology_no):
    """Retrieve patient by pathology number."""
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM patients WHERE pathology_no = ?", (pathology_no.strip(),))
        row = cursor.fetchone()
        return patient_row_to_dict(row)

def check_duplicate(db_path, pathology_no):
    """Check if a pathology number already exists."""
    return get_patient(db_path, pathology_no)

def parse_pathology_no(pathology_no):
    """Parses pathology number format: [Prefix]YYYYMMDDNN."""
    p = str(pathology_no).strip().upper()
    match = re.match(r"^([BLHT]?)(\d{4})(\d{2})(\d{2})(\d+)$", p)
    if not match:
        return {
            "valid": False,
            "prefix": "",
            "year": "",
            "month": "",
            "day": "",
            "seq": "",
            "submission_date": "",
            "submission_date_raw": ""
        }
    prefix, y, m, d, seq = match.groups()
    return {
        "valid": True,
        "prefix": prefix,
        "year": y,
        "month": m,
        "day": d,
        "seq": seq,
        "submission_date": f"{y}年{int(m)}月{int(d)}日",
        "submission_date_raw": f"{y}-{m}-{d}"
    }

def get_next_pathology_no(db_path, prefix="", date_str=None):
    """Calculate the next available pathology number for a given prefix and date."""
    prefix = (prefix or "").strip().upper()
    now = datetime.now()
    if date_str:
        clean_date = date_str.replace("-", "").replace("/", "")[:8]
    else:
        clean_date = now.strftime("%Y%m%d")

    pattern = f"{prefix}{clean_date}%"
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute(
            "SELECT pathology_no FROM patients WHERE pathology_no LIKE ? ORDER BY pathology_no",
            (pattern,)
        )
        rows = cursor.fetchall()

    max_seq = 0
    prefix_len = len(prefix) + len(clean_date)
    for row in rows:
        no = row["pathology_no"].strip().upper()
        suffix = no[prefix_len:]
        if suffix.isdigit():
            val = int(suffix)
            if val > max_seq:
                max_seq = val

    next_seq = max_seq + 1
    seq_str = f"{next_seq:02d}"
    return f"{prefix}{clean_date}{seq_str}"

def insert_patient(db_path, data):
    """Insert a new patient in entry workspace."""
    pathology_no = data.get("pathology_no", "").strip().upper()
    if not pathology_no:
        raise ValueError("病理号不能为空")

    existing = get_patient(db_path, pathology_no)
    if existing:
        raise ValueError(f"病理号 [{pathology_no}] 已存在！患者姓名：{existing['name']}")

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    today_raw = datetime.now().strftime("%Y-%m-%d")
    today_cn = datetime.now().strftime("%Y年%m月%d日")

    parsed = parse_pathology_no(pathology_no)
    sub_date = data.get("submission_date") or parsed["submission_date"] or today_cn
    sub_date_raw = data.get("submission_date_raw") or parsed["submission_date_raw"] or today_raw
    rep_date = data.get("report_date") or today_cn
    rep_date_raw = data.get("report_date_raw") or today_raw

    biopsy_sites = data.get("biopsy_sites", [])
    if not isinstance(biopsy_sites, list):
        if isinstance(biopsy_sites, str):
            biopsy_sites = [s.strip() for s in biopsy_sites.split(";") if s.strip()]
        else:
            biopsy_sites = []

    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("""
            INSERT INTO patients (
                pathology_no, prefix, name, gender, age,
                inpatient_no, outpatient_no, referring_doctor, clinical_diagnosis,
                image_count, biopsy_sites, medical_history,
                submission_date, submission_date_raw, report_date, report_date_raw,
                report_doctor, review_doctor, word_path, photo_dir,
                pathology_diag, microscopic_desc, selected_images, final_report_path,
                is_pending_review, is_needs_ihc, is_needs_recut, send_unit, department,
                review_status, archived, archive_dir,
                clinical_photo_dir, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            pathology_no,
            parsed["prefix"],
            data.get("name", "").strip(),
            data.get("gender", "女").strip(),
            str(data.get("age", "")).strip(),
            data.get("inpatient_no", "").strip(),
            data.get("outpatient_no", "").strip(),
            data.get("referring_doctor", "").strip(),
            data.get("clinical_diagnosis", "").strip(),
            int(data.get("image_count", 1)),
            json.dumps(biopsy_sites, ensure_ascii=False),
            data.get("medical_history", "").strip(),
            sub_date,
            sub_date_raw,
            rep_date,
            rep_date_raw,
            data.get("report_doctor", "").strip(),
            data.get("review_doctor", "").strip(),
            data.get("word_path", "").strip(),
            data.get("photo_dir", "").strip(),
            data.get("pathology_diag", "").strip(),
            data.get("microscopic_desc", "").strip(),
            json.dumps(data.get("selected_images", []), ensure_ascii=False),
            data.get("final_report_path", "").strip(),
            int(data.get("is_pending_review", 0)),
            int(data.get("is_needs_ihc", 0)),
            int(data.get("is_needs_recut", 0)),
            (data.get("send_unit") or "本院").strip() or "本院",
            (data.get("department") or "皮肤科").strip() or "皮肤科",
            data.get("review_status", "未审核"),
            int(data.get("archived", 0)),
            data.get("archive_dir", "").strip(),
            data.get("clinical_photo_dir", "").strip(),
            now_str,
            now_str
        ))
        conn.commit()
    return get_patient(db_path, pathology_no)

def update_patient(db_path, old_pathology_no, data):
    """Update basic patient information from entry workspace."""
    old_p = old_pathology_no.strip().upper()
    new_p = data.get("pathology_no", old_p).strip().upper()

    if new_p != old_p:
        existing = get_patient(db_path, new_p)
        if existing:
            raise ValueError(f"无法修改病理号：目标病理号 [{new_p}] 已被患者 [{existing['name']}] 使用")

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    parsed = parse_pathology_no(new_p)

    biopsy_sites = data.get("biopsy_sites", [])
    if not isinstance(biopsy_sites, list):
        if isinstance(biopsy_sites, str):
            biopsy_sites = [s.strip() for s in biopsy_sites.split(";") if s.strip()]
        else:
            biopsy_sites = []

    existing_old = get_patient(db_path, old_p)
    selected_images = data.get("selected_images", existing_old.get("selected_images", []) if existing_old else [])
    if isinstance(selected_images, str):
        try:
            selected_images = json.loads(selected_images)
        except Exception:
            selected_images = []

    final_report_path = data.get("final_report_path")
    if final_report_path is None and existing_old:
        final_report_path = existing_old.get("final_report_path", "")

    archived_val = data.get("archived")
    if archived_val is None:
        archived_val = existing_old.get("archived", 0) if existing_old else 0

    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE patients SET
                pathology_no = ?,
                prefix = ?,
                name = ?,
                gender = ?,
                age = ?,
                inpatient_no = ?,
                outpatient_no = ?,
                referring_doctor = ?,
                clinical_diagnosis = ?,
                image_count = ?,
                biopsy_sites = ?,
                medical_history = ?,
                submission_date = ?,
                submission_date_raw = ?,
                send_unit = ?,
                department = ?,
                report_doctor = ?,
                review_doctor = ?,
                word_path = ?,
                photo_dir = ?,
                final_report_path = ?,
                selected_images = ?,
                archived = ?,
                updated_at = ?
            WHERE pathology_no = ?
        """, (
            new_p,
            parsed["prefix"],
            data.get("name", "").strip(),
            data.get("gender", "女").strip(),
            str(data.get("age", "")).strip(),
            data.get("inpatient_no", "").strip(),
            data.get("outpatient_no", "").strip(),
            data.get("referring_doctor", "").strip(),
            data.get("clinical_diagnosis", "").strip(),
            int(data.get("image_count", 1)),
            json.dumps(biopsy_sites, ensure_ascii=False),
            data.get("medical_history", "").strip(),
            data.get("submission_date") or parsed["submission_date"],
            data.get("submission_date_raw") or parsed["submission_date_raw"],
            (data.get("send_unit") or "本院").strip() or "本院",
            (data.get("department") or "皮肤科").strip() or "皮肤科",
            data.get("report_doctor", "").strip(),
            data.get("review_doctor", "").strip(),
            data.get("word_path", "").strip(),
            data.get("photo_dir", "").strip(),
            str(final_report_path or "").strip(),
            json.dumps(selected_images, ensure_ascii=False),
            int(archived_val),
            now_str,
            old_p
        ))
        if new_p != old_p:
            cursor.execute(
                "UPDATE ihc_reports SET pathology_no = ?, updated_at = ? WHERE pathology_no = ?",
                (new_p, now_str, old_p)
            )
        conn.commit()
    return get_patient(db_path, new_p)

def update_patient_report_making(db_path, pathology_no, data):
    """
    Updates patient data from the Report Making workspace:
    microscopic description, pathological diagnosis, selected photos,
    pending review, IHC, final report path.
    If the patient was already archived (archived == 1), updates status to 2 (需要重新归档).
    """
    p_no = pathology_no.strip().upper()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    existing = get_patient(db_path, p_no)
    archived_val = existing.get("archived", 0) if existing else 0
    # If already archived, mark as needing re-archive (2)
    if archived_val in [1, 2]:
        archived_val = 2

    is_pending = 1 if data.get("is_pending_review") else 0
    is_ihc = 1 if data.get("is_needs_ihc") else 0
    is_recut = 1 if data.get("is_needs_recut") else 0

    # Calculate review_status
    if existing and existing.get("review_status") == "完成审核" and not (is_pending or is_recut):
        rev_status = "完成审核"
    else:
        fallback_status = data.get("review_status", existing.get("review_status", "已制作") if existing else "已制作")
        if not (is_pending or is_ihc or is_recut) and existing and existing.get("review_status") in ("待审核", "免疫组化", "重切", "待审核/免疫组化", "待审核/重切", "免疫组化/重切", "待审核/免疫组化/重切"):
            fallback_status = "未审核"
        rev_status = build_review_status(is_pending, is_ihc, is_recut, fallback=fallback_status)

    selected_images = data.get("selected_images", [])
    if isinstance(selected_images, str):
        try:
            selected_images = json.loads(selected_images)
        except Exception:
            selected_images = []

    rep_date = str(data.get("report_date") or "").strip()
    rep_date_raw = str(data.get("report_date_raw") or "").strip()

    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE patients SET
                pathology_diag = ?,
                microscopic_desc = ?,
                selected_images = ?,
                final_report_path = ?,
                is_pending_review = ?,
                is_needs_ihc = ?,
                is_needs_recut = ?,
                review_status = ?,
                archived = ?,
                report_doctor = coalesce(nullif(?, ''), report_doctor),
                review_doctor = coalesce(nullif(?, ''), review_doctor),
                report_date = coalesce(nullif(?, ''), report_date),
                report_date_raw = coalesce(nullif(?, ''), report_date_raw),
                review_completed_date = CASE WHEN ? = '完成审核' THEN review_completed_date ELSE '' END,
                review_completed_date_raw = CASE WHEN ? = '完成审核' THEN review_completed_date_raw ELSE '' END,
                approved_from_status = CASE WHEN ? = '完成审核' THEN approved_from_status ELSE '' END,
                updated_at = ?
            WHERE pathology_no = ?
        """, (
            data.get("pathology_diag", "").strip(),
            data.get("microscopic_desc", "").strip(),
            json.dumps(selected_images, ensure_ascii=False),
            data.get("final_report_path", "").strip(),
            is_pending,
            is_ihc,
            is_recut,
            rev_status,
            archived_val,
            data.get("report_doctor", "").strip(),
            data.get("review_doctor", "").strip(),
            rep_date,
            rep_date_raw,
            rev_status,
            rev_status,
            rev_status,
            now_str,
            p_no
        ))
        conn.commit()
    return get_patient(db_path, p_no)

def _format_cn_and_raw_date(date_raw=None):
    """Format an optional YYYY-MM-DD / YYYY年M月D日 string (or today) into (YYYY年MM月DD日, YYYY-MM-DD)."""
    s = str(date_raw or "").strip()
    if s:
        m = re.match(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$", s)
        if m:
            y, mo, d = m.groups()
            return f"{y}年{int(mo):02d}月{int(d):02d}日", f"{y}-{int(mo):02d}-{int(d):02d}"
        m_cn = re.match(r"^(\d{4})年(\d{1,2})月(\d{1,2})日?$", s)
        if m_cn:
            y, mo, d = m_cn.groups()
            return f"{y}年{int(mo):02d}月{int(d):02d}日", f"{y}-{int(mo):02d}-{int(d):02d}"
    now = datetime.now()
    return now.strftime("%Y年%m月%d日"), now.strftime("%Y-%m-%d")


def update_patient_status(db_path, pathology_no, review_status=None, archived=None, archive_dir=None):
    """
    Manually update review status and/or archived status from management console.
    """
    p_no = pathology_no.strip().upper()
    existing = get_patient(db_path, p_no)
    if not existing:
        return None

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    new_rev = review_status if review_status is not None else existing.get("review_status", "未审核")
    new_arch = int(archived) if archived is not None else existing.get("archived", 0)
    if archive_dir is not None:
        new_arch_dir = str(archive_dir).strip()
    elif new_arch == 0:
        new_arch_dir = ""
    else:
        new_arch_dir = existing.get("archive_dir", "") or ""

    is_pending = 1 if "待审核" in new_rev else 0
    is_ihc = 1 if ("免疫组化" in new_rev or (new_rev == "完成审核" and existing.get("is_needs_ihc") == 1)) else 0
    is_recut = 1 if "重切" in new_rev else 0

    comp_cn = existing.get("review_completed_date", "") or ""
    comp_raw = existing.get("review_completed_date_raw", "") or ""
    from_st = existing.get("approved_from_status", "") or ""
    if new_rev == "完成审核":
        is_pending = 0
        is_recut = 0
        if not comp_raw:
            comp_cn, comp_raw = _format_cn_and_raw_date()
        if not from_st and existing.get("review_status") != "完成审核":
            old_rev = str(existing.get("review_status") or "")
            old_p = (existing.get("is_pending_review") == 1) or ("待审核" in old_rev)
            old_r = (existing.get("is_needs_recut") == 1) or ("重切" in old_rev)
            from_st = build_review_status(old_p, False, old_r, fallback="待审核")
    else:
        comp_cn = ""
        comp_raw = ""
        from_st = ""

    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE patients SET
                review_status = ?,
                archived = ?,
                archive_dir = ?,
                is_pending_review = ?,
                is_needs_ihc = ?,
                is_needs_recut = ?,
                review_completed_date = ?,
                review_completed_date_raw = ?,
                approved_from_status = ?,
                updated_at = ?
            WHERE pathology_no = ?
        """, (new_rev, new_arch, new_arch_dir, is_pending, is_ihc, is_recut, comp_cn, comp_raw, from_st, now_str, p_no))
        conn.commit()
    return get_patient(db_path, p_no)

def delete_patient(db_path, pathology_no):
    """Delete a patient record from SQLite database after capturing a pre-delete snapshot."""
    p_no = pathology_no.strip().upper()
    if db_path and os.path.exists(db_path):
        try:
            backup_database(db_path, reason=f"pre_delete_{p_no}", max_backups=20)
        except Exception as e:
            print(f"[DB Backup] 删除患者前数据库备份失败，已保留现场提示: {e}")
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("DELETE FROM ihc_reports WHERE pathology_no = ?", (p_no,))
        cursor.execute("DELETE FROM patients WHERE pathology_no = ?", (p_no,))
        conn.commit()
    return True

def mark_patient_archived(db_path, pathology_no, archive_dir):
    """Mark a patient as archived with the archive folder path."""
    p_no = pathology_no.strip().upper()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE patients SET
                archived = 1,
                archive_dir = ?,
                updated_at = ?
            WHERE pathology_no = ?
        """, (archive_dir, now_str, p_no))
        conn.commit()
    return get_patient(db_path, p_no)

def mark_patient_approved(db_path, pathology_no, completed_date_raw=None):
    """Mark patient review as complete (完成审核), clearing both pending & recut flags and recording completion date."""
    p_no = pathology_no.strip().upper()
    existing = get_patient(db_path, p_no)
    if not existing:
        return None
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    rev_old = str(existing.get("review_status") or "")
    was_pending = (existing.get("is_pending_review") == 1) or ("待审核" in rev_old)
    was_recut = (existing.get("is_needs_recut") == 1) or ("重切" in rev_old)
    if was_pending or was_recut:
        from_status = build_review_status(was_pending, False, was_recut, fallback="待审核")
    else:
        from_status = str(existing.get("approved_from_status") or "").strip() or "待审核"

    comp_cn, comp_raw = _format_cn_and_raw_date(completed_date_raw)

    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE patients SET
                review_status = '完成审核',
                is_pending_review = 0,
                is_needs_recut = 0,
                approved_from_status = ?,
                review_completed_date = ?,
                review_completed_date_raw = ?,
                updated_at = ?
            WHERE pathology_no = ?
        """, (from_status, comp_cn, comp_raw, now_str, p_no))
        conn.commit()
    return get_patient(db_path, p_no)

SUB_DATE_EXPR = "COALESCE(NULLIF(submission_date_raw, ''), NULLIF(report_date_raw, ''), substr(created_at, 1, 10))"
REP_DATE_EXPR = "COALESCE(NULLIF(report_date_raw, ''), substr(created_at, 1, 10))"


def _append_date_filter(conditions, values, date_expr, single_date=None, start_date=None, end_date=None):
    """Append single-date or inclusive date-range SQL conditions for date_expr."""
    single = str(single_date or "").strip()
    if single:
        conditions.append(f"({date_expr} = ?)")
        values.append(single)
        return
    s_date = str(start_date or "").strip()
    e_date = str(end_date or "").strip()
    if s_date and e_date:
        conditions.append(f"({date_expr} BETWEEN ? AND ?)")
        values.extend([s_date, e_date])
    elif s_date:
        conditions.append(f"({date_expr} >= ?)")
        values.append(s_date)
    elif e_date:
        conditions.append(f"({date_expr} <= ?)")
        values.append(e_date)


def _append_prefix_filter(conditions, values, prefix=None, prefixes=None, alias=""):
    """Append single-prefix or multi-prefix SQL conditions."""
    col_prefix = f"{alias}.prefix" if alias else "prefix"
    if prefixes is not None:
        if "ALL" in prefixes or "所有" in prefixes:
            return
        prefix_conds = []
        for pfx in prefixes:
            pfx_clean = str(pfx).strip().upper()
            if pfx_clean in ("", "NONE", "普通", "无前缀"):
                prefix_conds.append(f"({col_prefix} = '' OR {col_prefix} IS NULL)")
            else:
                prefix_conds.append(f"UPPER({col_prefix}) = ?")
                values.append(pfx_clean)
        if prefix_conds:
            conditions.append("(" + " OR ".join(prefix_conds) + ")")
        else:
            # Empty non-None list explicitly checked -> match nothing
            conditions.append("1 = 0")
        return

    pfx_val = str(prefix or "").strip().upper()
    if pfx_val and pfx_val not in ("ALL", "所有"):
        if pfx_val in ("NONE", "普通", "无前缀"):
            conditions.append(f"({col_prefix} = '' OR {col_prefix} IS NULL)")
        else:
            conditions.append(f"UPPER({col_prefix}) = ?")
            values.append(pfx_val)


def _append_keyword_filter(conditions, values, keyword=None, full_fields=False, alias="", ihc_alias=""):
    """Append keyword LIKE filter across patient name, pathology_no, and key fields."""
    kw = str(keyword or "").strip()
    if not kw:
        return
    kw_like = f"%{kw}%"
    def _c(col):
        return f"{alias}.{col}" if alias else col

    field_list = ["name", "pathology_no", "inpatient_no", "outpatient_no", "clinical_diagnosis"]
    if full_fields:
        field_list.extend(["biopsy_sites", "referring_doctor"])
    field_list.append("pathology_diag")

    exprs = [f"COALESCE({_c(f)}, '') LIKE ?" for f in field_list]
    if ihc_alias:
        exprs.append(f"COALESCE({ihc_alias}.pathology_diag, '') LIKE ?")
    conditions.append("(" + " OR ".join(exprs) + ")")
    values.extend([kw_like] * len(exprs))


def get_today_patients(db_path, today_raw=None, report_date=None, submission_date=None, keyword=None):
    """
    Retrieve patients for the Entry workspace patient list.
    When called with no explicit filter parameters, defaults to today's report date.
    Passing report_date="" explicitly disables the report date filter (all dates).
    """
    conditions = []
    values = []

    if report_date is None and submission_date is None and keyword is None:
        effective_rep = today_raw or datetime.now().strftime("%Y-%m-%d")
        _append_date_filter(conditions, values, REP_DATE_EXPR, single_date=effective_rep)
    else:
        _append_date_filter(conditions, values, REP_DATE_EXPR, single_date=report_date)
        _append_date_filter(conditions, values, SUB_DATE_EXPR, single_date=submission_date)
        _append_keyword_filter(conditions, values, keyword=keyword)

    sql = "SELECT * FROM patients"
    if conditions:
        sql += " WHERE " + " AND ".join(conditions)
    sql += " ORDER BY pathology_no ASC LIMIT 200"

    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute(sql, values)
        rows = cursor.fetchall()
        return [patient_row_to_dict(r) for r in rows]


def get_patients_for_report_making(db_path, date_raw=None, keyword=None, report_date=None, submission_date=None,
                                   progress_filter=None, flag_filter=None, limit=200):
    """
    Retrieve patients for Report Making workspace.
    Supports filtering by report_date, submission_date, keyword, progress_filter, and flag_filter.
    """
    conditions = []
    values = []

    if report_date is not None or submission_date is not None:
        _append_date_filter(conditions, values, REP_DATE_EXPR, single_date=report_date)
        _append_date_filter(conditions, values, SUB_DATE_EXPR, single_date=submission_date)
    elif date_raw:
        conditions.append("(report_date_raw = ? OR submission_date_raw = ? OR created_at LIKE ?)")
        values.extend([date_raw, date_raw, f"{date_raw}%"])

    prog = str(progress_filter or "").strip().upper()
    if prog == "UNSAVED":
        conditions.append("(archived = 0 AND (final_report_path IS NULL OR TRIM(final_report_path) = ''))")
    elif prog == "SAVED_UNARCHIVED":
        conditions.append("(archived = 0 AND final_report_path IS NOT NULL AND TRIM(final_report_path) != '')")
    elif prog == "REARCHIVE":
        conditions.append("(archived = 2 OR (review_status = '完成审核' AND archived != 1))")
    elif prog == "ARCHIVED":
        conditions.append("(archived = 1)")

    flag = str(flag_filter or "").strip().upper()
    if flag == "NORMAL":
        conditions.append(
            "(is_pending_review = 0 AND is_needs_recut = 0 AND is_needs_ihc = 0 "
            "AND (review_status IS NULL OR review_status IN ('', '无', '未审核', '已制作', '无需审核')))"
        )
    elif flag == "PENDING":
        conditions.append("((is_pending_review = 1 OR review_status LIKE '%待审核%') AND COALESCE(review_status, '') != '完成审核')")
    elif flag == "RECUT":
        conditions.append("((is_needs_recut = 1 OR review_status LIKE '%重切%') AND COALESCE(review_status, '') != '完成审核')")
    elif flag == "IHC":
        conditions.append("(is_needs_ihc = 1 OR review_status LIKE '%免疫组化%')")
    elif flag == "APPROVED":
        conditions.append("(review_status = '完成审核')")

    _append_keyword_filter(conditions, values, keyword=keyword)

    sql = "SELECT * FROM patients"
    if conditions:
        sql += " WHERE " + " AND ".join(conditions)
    sql += " ORDER BY pathology_no ASC"
    if limit is not None and int(limit) > 0:
        sql += f" LIMIT {int(limit)}"

    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute(sql, values)
        rows = cursor.fetchall()
        return [patient_row_to_dict(r) for r in rows]


def get_patients_for_review(db_path, include_approved=False, report_date=None, submission_date=None, keyword=None, status_filter=None):
    """
    Retrieve patients for Report Review workspace.
    Supports status_filter ('pending_all', 'pending', 'recut', 'approved_unarchived', 'approved_archived', 'all')
    as well as legacy include_approved toggle, report/submission dates, and keyword.
    """
    sf = str(status_filter or "").strip().lower()
    if sf == "pending":
        conditions = [
            "(is_pending_review = 1 OR review_status LIKE '%待审核%')",
            "COALESCE(review_status, '') != '完成审核'"
        ]
    elif sf == "recut":
        conditions = [
            "(is_needs_recut = 1 OR review_status LIKE '%重切%')",
            "COALESCE(review_status, '') != '完成审核'"
        ]
    elif sf == "approved_unarchived":
        conditions = [
            "review_status = '完成审核'",
            "archived IN (0, 2)"
        ]
    elif sf == "approved_archived":
        conditions = [
            "review_status = '完成审核'",
            "archived = 1"
        ]
    elif sf == "all":
        conditions = [
            "(is_pending_review = 1 OR is_needs_recut = 1 "
            "OR review_status LIKE '%待审核%' OR review_status LIKE '%重切%' "
            "OR review_status = '完成审核')"
        ]
    elif sf == "pending_all":
        conditions = [
            "(is_pending_review = 1 OR is_needs_recut = 1 "
            "OR review_status LIKE '%待审核%' OR review_status LIKE '%重切%')",
            "COALESCE(review_status, '') != '完成审核'"
        ]
    elif include_approved:
        conditions = [
            "(is_pending_review = 1 OR is_needs_recut = 1 "
            "OR review_status LIKE '%待审核%' OR review_status LIKE '%重切%' "
            "OR review_status = '完成审核')"
        ]
    else:
        conditions = [
            "(is_pending_review = 1 OR is_needs_recut = 1 "
            "OR review_status LIKE '%待审核%' OR review_status LIKE '%重切%')",
            "COALESCE(review_status, '') != '完成审核'"
        ]
    values = []

    _append_date_filter(conditions, values, REP_DATE_EXPR, single_date=report_date)
    _append_date_filter(conditions, values, SUB_DATE_EXPR, single_date=submission_date)
    _append_keyword_filter(conditions, values, keyword=keyword)

    sql = "SELECT * FROM patients WHERE " + " AND ".join(conditions) + " ORDER BY pathology_no ASC"
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute(sql, values)
        rows = cursor.fetchall()
        return [patient_row_to_dict(r) for r in rows]


def ihc_row_to_dict(row):
    """Convert SQLite ihc_reports row to dictionary, parsing JSON fields."""
    if not row:
        return None
    d = dict(row)
    if isinstance(d.get("biopsy_sites"), str):
        try:
            d["biopsy_sites"] = json.loads(d["biopsy_sites"])
        except Exception:
            d["biopsy_sites"] = [d["biopsy_sites"]] if d["biopsy_sites"] else []
    if isinstance(d.get("selected_images"), str):
        try:
            d["selected_images"] = json.loads(d["selected_images"])
        except Exception:
            d["selected_images"] = []

    if isinstance(d.get("doc_sync_meta"), str):
        try:
            parsed_meta = json.loads(d["doc_sync_meta"])
            d["doc_sync_meta"] = parsed_meta if isinstance(parsed_meta, dict) else {}
        except Exception:
            d["doc_sync_meta"] = {}
    elif d.get("doc_sync_meta") is None:
        d["doc_sync_meta"] = {}
    return d


def get_ihc_report(db_path, pathology_no):
    """Retrieve the independent IHC report record for a patient."""
    p_no = str(pathology_no or "").strip().upper()
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM ihc_reports WHERE pathology_no = ?", (p_no,))
        return ihc_row_to_dict(cursor.fetchone())


def get_all_ihc_reports_map(db_path, pathology_nos=None):
    """Batch-load ihc_reports rows into a {pathology_no: dict} map using a single SQLite query."""
    if not db_path or not os.path.exists(db_path):
        return {}
    clean_nos = []
    if pathology_nos is not None:
        clean_nos = list(dict.fromkeys(str(n or "").strip().upper() for n in pathology_nos if str(n or "").strip()))
        if not clean_nos:
            return {}
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        if clean_nos and len(clean_nos) <= 900:
            placeholders = ",".join(["?"] * len(clean_nos))
            cursor.execute(f"SELECT * FROM ihc_reports WHERE pathology_no IN ({placeholders})", clean_nos)
        else:
            cursor.execute("SELECT * FROM ihc_reports")
        rows = cursor.fetchall()
        out = {}
        for r in rows:
            d = ihc_row_to_dict(r)
            if d and d.get("pathology_no"):
                out[d["pathology_no"].strip().upper()] = d
        return out


def upsert_ihc_report(db_path, pathology_no, data, mode="create"):
    """Create or update an independent IHC report record without altering patients table."""
    p_no = str(pathology_no or "").strip().upper()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    existing = get_ihc_report(db_path, p_no)

    biopsy_sites = data.get("biopsy_sites")
    if biopsy_sites is None:
        biopsy_sites = existing.get("biopsy_sites", []) if existing else []
    elif isinstance(biopsy_sites, str):
        try:
            biopsy_sites = json.loads(biopsy_sites)
        except Exception:
            biopsy_sites = [s.strip() for s in biopsy_sites.split(";") if s.strip()]

    selected_images = data.get("selected_images")
    if selected_images is None:
        selected_images = existing.get("selected_images", []) if existing else []
    elif isinstance(selected_images, str):
        try:
            selected_images = json.loads(selected_images)
        except Exception:
            selected_images = []

    if mode == "save" and existing:
        arch_val = 2 if existing.get("archived", 0) in (1, 2) else 0
        arch_file = existing.get("archive_file", "")
    else:
        arch_val = int(data.get("archived", 0))
        arch_file = str(data.get("archive_file", "")).strip()

    ihc_created = int(data.get("ihc_created", existing.get("ihc_created", 1) if existing else 1))
    if "ihc_saved" in data and data.get("ihc_saved") is not None:
        ihc_saved = int(data.get("ihc_saved"))
    elif mode == "save":
        ihc_saved = 1
    elif mode == "create":
        ihc_saved = 0
    else:
        ihc_saved = int(existing.get("ihc_saved", 0) if existing else 0)
    ihc_dir = str(data.get("ihc_dir", existing.get("ihc_dir", "") if existing else "")).strip()
    ihc_doc_path = str(data.get("ihc_doc_path", existing.get("ihc_doc_path", "") if existing else "")).strip()
    ihc_photo_dir = str(data.get("ihc_photo_dir", existing.get("ihc_photo_dir", "") if existing else "")).strip()
    src_arch_path = str(data.get("source_archive_path", existing.get("source_archive_path", "") if existing else "")).strip()
    src_arch_name = str(data.get("source_archive_filename", existing.get("source_archive_filename", "") if existing else "")).strip()

    rep_doc = str(data.get("report_doctor", existing.get("report_doctor", "") if existing else "")).strip()
    rev_doc = str(data.get("review_doctor", existing.get("review_doctor", "") if existing else "")).strip()
    rep_date = str(data.get("report_date", existing.get("report_date", "") if existing else "")).strip()
    rep_date_raw = str(data.get("report_date_raw", existing.get("report_date_raw", "") if existing else "")).strip()
    if mode == "create":
        ihc_created_cn, ihc_created_raw = _format_cn_and_raw_date(
            data.get("ihc_created_date_raw") or data.get("ihc_created_date")
        )
    else:
        ihc_created_cn = str(existing.get("ihc_created_date", "") if existing else "").strip()
        ihc_created_raw = str(existing.get("ihc_created_date_raw", "") if existing else "").strip()
    micro_desc = str(data.get("microscopic_desc", existing.get("microscopic_desc", "") if existing else "")).strip()
    patho_diag = str(data.get("pathology_diag", existing.get("pathology_diag", "") if existing else "")).strip()
    img_cnt = int(data.get("image_count", existing.get("image_count", 1) if existing else 1) or 1)
    created_at = existing.get("created_at", now_str) if existing else now_str

    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("""
            INSERT INTO ihc_reports (
                pathology_no, ihc_created, ihc_saved, ihc_dir, ihc_doc_path, ihc_photo_dir,
                source_archive_path, source_archive_filename,
                report_doctor, review_doctor, report_date, report_date_raw,
                ihc_created_date, ihc_created_date_raw,
                microscopic_desc, pathology_diag, selected_images, image_count, biopsy_sites,
                archived, archive_file, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(pathology_no) DO UPDATE SET
                ihc_created = excluded.ihc_created,
                ihc_saved = excluded.ihc_saved,
                ihc_dir = excluded.ihc_dir,
                ihc_doc_path = excluded.ihc_doc_path,
                ihc_photo_dir = excluded.ihc_photo_dir,
                source_archive_path = excluded.source_archive_path,
                source_archive_filename = excluded.source_archive_filename,
                report_doctor = excluded.report_doctor,
                review_doctor = excluded.review_doctor,
                report_date = excluded.report_date,
                report_date_raw = excluded.report_date_raw,
                ihc_created_date = excluded.ihc_created_date,
                ihc_created_date_raw = excluded.ihc_created_date_raw,
                microscopic_desc = excluded.microscopic_desc,
                pathology_diag = excluded.pathology_diag,
                selected_images = excluded.selected_images,
                image_count = excluded.image_count,
                biopsy_sites = excluded.biopsy_sites,
                archived = excluded.archived,
                archive_file = excluded.archive_file,
                updated_at = excluded.updated_at
        """, (
            p_no, ihc_created, ihc_saved, ihc_dir, ihc_doc_path, ihc_photo_dir,
            src_arch_path, src_arch_name,
            rep_doc, rev_doc, rep_date, rep_date_raw,
            ihc_created_cn, ihc_created_raw,
            micro_desc, patho_diag,
            json.dumps(selected_images, ensure_ascii=False),
            img_cnt,
            json.dumps(biopsy_sites, ensure_ascii=False),
            arch_val, arch_file, created_at, now_str
        ))
        conn.commit()
    return get_ihc_report(db_path, p_no)


def mark_ihc_archived(db_path, pathology_no, archive_file):
    """Mark an IHC report as archived in ihc_reports table."""
    p_no = str(pathology_no or "").strip().upper()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE ihc_reports SET
                archived = 1,
                ihc_saved = 1,
                archive_file = ?,
                updated_at = ?
            WHERE pathology_no = ?
        """, (archive_file, now_str, p_no))
        conn.commit()
    return get_ihc_report(db_path, p_no)


def revoke_ihc_archive_db(db_path, pathology_no):
    """Revoke archive status of an IHC report in ihc_reports table."""
    p_no = str(pathology_no or "").strip().upper()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE ihc_reports SET
                archived = 0,
                ihc_saved = 1,
                archive_file = '',
                updated_at = ?
            WHERE pathology_no = ?
        """, (now_str, p_no))
        conn.commit()
    return get_ihc_report(db_path, p_no)


def update_patient_doc_sync_meta(db_path, pathology_no, doc_sync_meta):
    """Persist doc_sync_meta fingerprint dictionary on patients table."""
    p_no = str(pathology_no or "").strip().upper()
    meta_json = json.dumps(doc_sync_meta if isinstance(doc_sync_meta, dict) else {}, ensure_ascii=False)
    with get_connection(db_path) as conn:
        conn.execute(
            "UPDATE patients SET doc_sync_meta = ? WHERE pathology_no = ?",
            (meta_json, p_no)
        )
        conn.commit()
    return get_patient(db_path, p_no)


def update_ihc_doc_sync_meta(db_path, pathology_no, doc_sync_meta):
    """Persist doc_sync_meta fingerprint dictionary on ihc_reports table."""
    p_no = str(pathology_no or "").strip().upper()
    meta_json = json.dumps(doc_sync_meta if isinstance(doc_sync_meta, dict) else {}, ensure_ascii=False)
    with get_connection(db_path) as conn:
        conn.execute(
            "UPDATE ihc_reports SET doc_sync_meta = ? WHERE pathology_no = ?",
            (meta_json, p_no)
        )
        conn.commit()
    return get_ihc_report(db_path, p_no)


def update_patient_fields_from_external(db_path, pathology_no, updates):
    """Selectively update parsed external Word fields (demographics/report/paths/archived) on patients."""
    p_no = str(pathology_no or "").strip().upper()
    existing = get_patient(db_path, p_no)
    if not existing:
        return None
    allowed = {
        "name", "gender", "age", "inpatient_no", "outpatient_no",
        "referring_doctor", "clinical_diagnosis", "image_count", "biopsy_sites",
        "medical_history", "submission_date", "submission_date_raw",
        "report_date", "report_date_raw", "report_doctor", "review_doctor",
        "word_path", "photo_dir", "pathology_diag", "microscopic_desc",
        "selected_images", "final_report_path", "send_unit", "department",
        "review_status", "archived", "archive_dir", "doc_sync_meta"
    }
    set_clauses = []
    values = []
    for k, v in (updates or {}).items():
        if k not in allowed:
            continue
        if k in ("biopsy_sites", "selected_images", "doc_sync_meta"):
            if isinstance(v, (dict, list)):
                v = json.dumps(v, ensure_ascii=False)
        set_clauses.append(f"{k} = ?")
        values.append(v)
    if not set_clauses:
        return existing
    set_clauses.append("updated_at = ?")
    values.append(datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    values.append(p_no)
    sql = "UPDATE patients SET " + ", ".join(set_clauses) + " WHERE pathology_no = ?"
    with get_connection(db_path) as conn:
        conn.execute(sql, values)
        conn.commit()
    return get_patient(db_path, p_no)


def update_ihc_fields_from_external(db_path, pathology_no, updates):
    """Selectively update parsed external Word fields on ihc_reports."""
    p_no = str(pathology_no or "").strip().upper()
    existing = get_ihc_report(db_path, p_no)
    if not existing:
        return None
    allowed = {
        "ihc_saved", "ihc_dir", "ihc_doc_path", "ihc_photo_dir", "source_archive_path",
        "source_archive_filename", "report_doctor", "review_doctor",
        "report_date", "report_date_raw", "microscopic_desc", "pathology_diag",
        "selected_images", "image_count", "biopsy_sites", "archived",
        "archive_file", "doc_sync_meta"
    }
    set_clauses = []
    values = []
    for k, v in (updates or {}).items():
        if k not in allowed:
            continue
        if k in ("biopsy_sites", "selected_images", "doc_sync_meta"):
            if isinstance(v, (dict, list)):
                v = json.dumps(v, ensure_ascii=False)
        set_clauses.append(f"{k} = ?")
        values.append(v)
    if not set_clauses:
        return existing
    set_clauses.append("updated_at = ?")
    values.append(datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    values.append(p_no)
    sql = "UPDATE ihc_reports SET " + ", ".join(set_clauses) + " WHERE pathology_no = ?"
    with get_connection(db_path) as conn:
        conn.execute(sql, values)
        conn.commit()
    return get_ihc_report(db_path, p_no)


def update_ihc_paths(db_path, pathology_no, ihc_dir, ihc_doc_path, ihc_photo_dir,
                     selected_images=None, mark_rearchive=False,
                     source_archive_path=None, source_archive_filename=None,
                     doc_sync_meta=None):
    """Update IHC directory/document/photo/source paths after patient rename."""
    p_no = str(pathology_no or "").strip().upper()
    existing = get_ihc_report(db_path, p_no)
    if not existing:
        return None
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    arch_val = existing.get("archived", 0)
    if mark_rearchive and arch_val in (1, 2):
        arch_val = 2
    sel_imgs = selected_images if selected_images is not None else existing.get("selected_images", [])
    src_arch_p = source_archive_path if source_archive_path is not None else existing.get("source_archive_path", "")
    src_arch_fn = source_archive_filename if source_archive_filename is not None else existing.get("source_archive_filename", "")
    meta_dict = doc_sync_meta if doc_sync_meta is not None else existing.get("doc_sync_meta", {})
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE ihc_reports SET
                ihc_dir = ?,
                ihc_doc_path = ?,
                ihc_photo_dir = ?,
                source_archive_path = ?,
                source_archive_filename = ?,
                selected_images = ?,
                archived = ?,
                doc_sync_meta = ?,
                updated_at = ?
            WHERE pathology_no = ?
        """, (
            ihc_dir,
            ihc_doc_path,
            ihc_photo_dir,
            src_arch_p,
            src_arch_fn,
            json.dumps(sel_imgs, ensure_ascii=False),
            int(arch_val),
            json.dumps(meta_dict if isinstance(meta_dict, dict) else {}, ensure_ascii=False),
            now_str,
            p_no
        ))
        conn.commit()
    return get_ihc_report(db_path, p_no)


def delete_ihc_report_and_clear_status(db_path, pathology_no):
    """
    Delete the independent IHC report row from ihc_reports and completely clear the
    patient's IHC flag/status in patients table so it becomes an ordinary report.
    """
    p_no = str(pathology_no or "").strip().upper()
    existing = get_patient(db_path, p_no)
    if not existing:
        return None

    old_rev = str(existing.get("review_status", "") or "").strip()
    is_pending = 1 if (existing.get("is_pending_review") == 1 or "待审核" in old_rev) else 0
    is_recut = 1 if (existing.get("is_needs_recut") == 1 or "重切" in old_rev) else 0

    if old_rev == "完成审核" and not is_pending and not is_recut:
        new_rev = "完成审核"
    elif is_pending or is_recut:
        new_rev = build_review_status(bool(is_pending), False, bool(is_recut))
    else:
        new_rev = "已制作" if str(existing.get("final_report_path") or "").strip() else "未审核"

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("DELETE FROM ihc_reports WHERE pathology_no = ?", (p_no,))
        cursor.execute("""
            UPDATE patients SET
                is_needs_ihc = 0,
                review_status = ?,
                updated_at = ?
            WHERE pathology_no = ?
        """, (new_rev, now_str, p_no))
        conn.commit()
    return get_patient(db_path, p_no)


def _extract_joined_ihc_dict(row_dict):
    """Pop ihc_* aliased columns from joined query row into a nested ihc_report dict."""
    ihc_keys = {
        "ihc_created": "ihc_created",
        "ihc_saved": "ihc_saved",
        "ihc_dir": "ihc_dir",
        "ihc_doc_path": "ihc_doc_path",
        "ihc_photo_dir": "ihc_photo_dir",
        "ihc_source_archive_path": "source_archive_path",
        "ihc_source_archive_filename": "source_archive_filename",
        "ihc_report_doctor": "report_doctor",
        "ihc_review_doctor": "review_doctor",
        "ihc_report_date": "report_date",
        "ihc_report_date_raw": "report_date_raw",
        "ihc_created_date": "ihc_created_date",
        "ihc_created_date_raw": "ihc_created_date_raw",
        "ihc_microscopic_desc": "microscopic_desc",
        "ihc_pathology_diag": "pathology_diag",
        "ihc_selected_images": "selected_images",
        "ihc_image_count": "image_count",
        "ihc_biopsy_sites": "biopsy_sites",
        "ihc_archived": "archived",
        "ihc_archive_file": "archive_file",
        "ihc_doc_sync_meta": "doc_sync_meta"
    }
    ihc = {}
    for alias, target in ihc_keys.items():
        if alias in row_dict:
            ihc[target] = row_dict.pop(alias)
    ihc["pathology_no"] = row_dict.get("pathology_no", "")
    ihc["ihc_created"] = int(ihc.get("ihc_created") or 0)
    ihc["ihc_saved"] = int(ihc.get("ihc_saved") or 0)
    ihc["archived"] = int(ihc.get("archived") or 0)
    ihc["image_count"] = int(ihc.get("image_count") or row_dict.get("image_count") or 1)
    for json_field in ("selected_images", "biopsy_sites", "doc_sync_meta"):
        val = ihc.get(json_field)
        if isinstance(val, str):
            try:
                ihc[json_field] = json.loads(val)
            except Exception:
                ihc[json_field] = {} if json_field == "doc_sync_meta" else []
        elif val is None:
            ihc[json_field] = {} if json_field == "doc_sync_meta" else []
    row_dict["ihc_report"] = ihc
    return row_dict


def get_patients_for_ihc(db_path, report_date=None, submission_date=None, keyword=None, status_filter=None):
    """
    Retrieve patients tagged with 免疫组化 (or having created IHC reports) for the IHC workspace.
    Supports status_filter:
      - 'not_created': 未创建免疫组化报告
      - 'created_unsaved': 已创建未保存
      - 'saved_unarchived': 已保存未归档 (包含 archived=2 组化需重归)
      - 'archived': 已归档
      - 'all' / None: 所有免疫组化相关患者
    """
    conditions = [
        "(p.is_needs_ihc = 1 OR p.review_status LIKE '%免疫组化%' OR COALESCE(ihc.ihc_created, 0) = 1)"
    ]
    sf = str(status_filter or "").strip().lower()
    if sf == "not_created":
        conditions.append("COALESCE(ihc.ihc_created, 0) = 0")
    elif sf == "created_unsaved":
        conditions.append("(COALESCE(ihc.ihc_created, 0) = 1 AND COALESCE(ihc.archived, 0) = 0 AND COALESCE(ihc.ihc_saved, 0) = 0)")
    elif sf == "saved_unarchived":
        conditions.append(
            "(COALESCE(ihc.ihc_created, 0) = 1 AND "
            "(COALESCE(ihc.archived, 0) = 2 OR (COALESCE(ihc.archived, 0) = 0 AND COALESCE(ihc.ihc_saved, 0) = 1)))"
        )
    elif sf == "archived":
        conditions.append("(COALESCE(ihc.ihc_created, 0) = 1 AND COALESCE(ihc.archived, 0) = 1)")
    values = []

    ihc_rep_expr = "COALESCE(NULLIF(ihc.report_date_raw, ''), NULLIF(p.report_date_raw, ''), substr(p.created_at, 1, 10))"
    p_sub_expr = "COALESCE(NULLIF(p.submission_date_raw, ''), NULLIF(p.report_date_raw, ''), substr(p.created_at, 1, 10))"
    _append_date_filter(conditions, values, ihc_rep_expr, single_date=report_date)
    _append_date_filter(conditions, values, p_sub_expr, single_date=submission_date)

    kw = str(keyword or "").strip()
    if kw:
        kw_like = f"%{kw}%"
        conditions.append(
            "(p.name LIKE ? OR p.pathology_no LIKE ? OR p.inpatient_no LIKE ? OR p.outpatient_no LIKE ? "
            "OR p.clinical_diagnosis LIKE ? OR p.pathology_diag LIKE ? OR COALESCE(ihc.pathology_diag, '') LIKE ?)"
        )
        values.extend([kw_like] * 7)

    sql = """
        SELECT p.*,
               ihc.ihc_created AS ihc_created,
               ihc.ihc_saved AS ihc_saved,
               ihc.ihc_dir AS ihc_dir,
               ihc.ihc_doc_path AS ihc_doc_path,
               ihc.ihc_photo_dir AS ihc_photo_dir,
               ihc.source_archive_path AS ihc_source_archive_path,
               ihc.source_archive_filename AS ihc_source_archive_filename,
               ihc.report_doctor AS ihc_report_doctor,
               ihc.review_doctor AS ihc_review_doctor,
               ihc.report_date AS ihc_report_date,
               ihc.report_date_raw AS ihc_report_date_raw,
               ihc.ihc_created_date AS ihc_created_date,
               ihc.ihc_created_date_raw AS ihc_created_date_raw,
               ihc.microscopic_desc AS ihc_microscopic_desc,
               ihc.pathology_diag AS ihc_pathology_diag,
               ihc.selected_images AS ihc_selected_images,
               ihc.image_count AS ihc_image_count,
               ihc.biopsy_sites AS ihc_biopsy_sites,
               ihc.archived AS ihc_archived,
               ihc.archive_file AS ihc_archive_file,
               ihc.doc_sync_meta AS ihc_doc_sync_meta
        FROM patients p
        LEFT JOIN ihc_reports ihc ON p.pathology_no = ihc.pathology_no
        WHERE """ + " AND ".join(conditions) + " ORDER BY p.pathology_no ASC"

    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute(sql, values)
        rows = cursor.fetchall()
        return [_extract_joined_ihc_dict(patient_row_to_dict(r)) for r in rows]


def search_patients(db_path, query_params, limit=300):
    """
    Search patients across date ranges, prefix, dedicated pathology_diag, keywords,
    and orthogonal cross-module statuses (primary progress, review/recut, IHC report).
    Also preserves backward compatibility for legacy 'archived' and 'review_status' values.
    """
    conditions = []
    values = []

    p_sub_expr = "COALESCE(NULLIF(p.submission_date_raw, ''), NULLIF(p.report_date_raw, ''), substr(p.created_at, 1, 10))"
    p_rep_expr = "COALESCE(NULLIF(p.report_date_raw, ''), substr(p.created_at, 1, 10))"

    # 1. Date range filter (by submission date)
    _append_date_filter(
        conditions,
        values,
        p_sub_expr,
        start_date=query_params.get("start_date", ""),
        end_date=query_params.get("end_date", "")
    )

    # 1b. Report date range filter
    _append_date_filter(
        conditions,
        values,
        p_rep_expr,
        start_date=query_params.get("report_start_date", ""),
        end_date=query_params.get("report_end_date", "")
    )

    # 2. Prefix filter
    _append_prefix_filter(conditions, values, prefix=query_params.get("prefix", ""), alias="p")

    # 3. Primary report making/archive progress filter (with legacy archived fallback)
    prog = str(query_params.get("progress", "") or "").strip().upper()
    if prog and prog not in ("ALL", "所有"):
        if prog == "UNSAVED":
            conditions.append("(COALESCE(p.archived, 0) = 0 AND (p.final_report_path IS NULL OR TRIM(p.final_report_path) = ''))")
        elif prog == "SAVED_UNARCHIVED":
            conditions.append("(COALESCE(p.archived, 0) = 0 AND p.final_report_path IS NOT NULL AND TRIM(p.final_report_path) != '')")
        elif prog == "REARCHIVE":
            conditions.append("(COALESCE(p.archived, 0) = 2)")
        elif prog == "UNARCHIVED_ALL":
            conditions.append("(COALESCE(p.archived, 0) IN (0, 2))")
        elif prog == "ARCHIVED":
            conditions.append("(COALESCE(p.archived, 0) = 1)")
    else:
        archived_val = str(query_params.get("archived", "") or "").strip().upper()
        if archived_val != "" and archived_val not in ("ALL", "所有"):
            try:
                conditions.append("COALESCE(p.archived, 0) = ?")
                values.append(int(archived_val))
            except ValueError:
                pass

    # 4. Review / recut status filter (covering exclusive, coexisting, approved sources, and legacy aliases)
    rev_status = str(query_params.get("review_status", "") or "").strip()
    rev_upper = rev_status.upper()
    if rev_status and rev_upper not in ("ALL", "所有"):
        if rev_upper in ("NORMAL", "NONE") or rev_status in ("普通", "无需审核"):
            conditions.append(
                "(COALESCE(p.is_pending_review, 0) = 0 AND COALESCE(p.is_needs_recut, 0) = 0 "
                "AND COALESCE(p.review_status, '') != '完成审核' "
                "AND COALESCE(p.review_status, '') NOT LIKE '%待审核%' "
                "AND COALESCE(p.review_status, '') NOT LIKE '%重切%')"
            )
        elif rev_upper == "PENDING_OR_RECUT":
            conditions.append(
                "((COALESCE(p.is_pending_review, 0) = 1 OR COALESCE(p.is_needs_recut, 0) = 1 "
                "OR p.review_status LIKE '%待审核%' OR p.review_status LIKE '%重切%') "
                "AND COALESCE(p.review_status, '') != '完成审核')"
            )
        elif rev_upper == "PENDING_ONLY":
            conditions.append(
                "((COALESCE(p.is_pending_review, 0) = 1 OR p.review_status LIKE '%待审核%') "
                "AND COALESCE(p.is_needs_recut, 0) = 0 AND COALESCE(p.review_status, '') NOT LIKE '%重切%' "
                "AND COALESCE(p.review_status, '') != '完成审核')"
            )
        elif rev_upper == "RECUT_ONLY":
            conditions.append(
                "((COALESCE(p.is_needs_recut, 0) = 1 OR p.review_status LIKE '%重切%') "
                "AND COALESCE(p.is_pending_review, 0) = 0 AND COALESCE(p.review_status, '') NOT LIKE '%待审核%' "
                "AND COALESCE(p.review_status, '') != '完成审核')"
            )
        elif rev_upper == "PENDING_AND_RECUT":
            conditions.append(
                "((COALESCE(p.is_pending_review, 0) = 1 OR p.review_status LIKE '%待审核%') "
                "AND (COALESCE(p.is_needs_recut, 0) = 1 OR p.review_status LIKE '%重切%') "
                "AND COALESCE(p.review_status, '') != '完成审核')"
            )
        elif rev_upper == "PENDING" or rev_status == "待审核":
            conditions.append(
                "((COALESCE(p.is_pending_review, 0) = 1 OR p.review_status LIKE '%待审核%') "
                "AND COALESCE(p.review_status, '') != '完成审核')"
            )
        elif rev_upper == "RECUT" or rev_status == "重切":
            conditions.append(
                "((COALESCE(p.is_needs_recut, 0) = 1 OR p.review_status LIKE '%重切%') "
                "AND COALESCE(p.review_status, '') != '完成审核')"
            )
        elif rev_upper == "APPROVED" or rev_status == "完成审核":
            conditions.append("p.review_status = '完成审核'")
        elif rev_upper == "APPROVED_FROM_PENDING":
            conditions.append("(p.review_status = '完成审核' AND COALESCE(p.approved_from_status, '') LIKE '%待审核%')")
        elif rev_upper == "APPROVED_FROM_RECUT":
            conditions.append("(p.review_status = '完成审核' AND COALESCE(p.approved_from_status, '') LIKE '%重切%')")
        elif rev_status == "免疫组化":
            conditions.append(
                "(p.review_status LIKE '%免疫组化%' OR COALESCE(p.is_needs_ihc, 0) = 1 OR COALESCE(ihc.ihc_created, 0) = 1)"
            )
        else:
            conditions.append("p.review_status = ?")
            values.append(rev_status)

    # 5. Independent IHC module status filter (orthogonal to primary progress and review status)
    ihc_status = str(query_params.get("ihc_status", "") or "").strip().upper()
    if ihc_status and ihc_status not in ("ALL", "所有"):
        if ihc_status in ("NONE", "NO_IHC"):
            conditions.append(
                "(COALESCE(p.is_needs_ihc, 0) = 0 AND COALESCE(p.review_status, '') NOT LIKE '%免疫组化%' AND COALESCE(ihc.ihc_created, 0) = 0)"
            )
        elif ihc_status == "ANY":
            conditions.append(
                "(COALESCE(p.is_needs_ihc, 0) = 1 OR COALESCE(p.review_status, '') LIKE '%免疫组化%' OR COALESCE(ihc.ihc_created, 0) = 1)"
            )
        elif ihc_status == "NOT_CREATED":
            conditions.append(
                "((COALESCE(p.is_needs_ihc, 0) = 1 OR COALESCE(p.review_status, '') LIKE '%免疫组化%') AND COALESCE(ihc.ihc_created, 0) = 0)"
            )
        elif ihc_status == "CREATED_UNSAVED":
            conditions.append("(COALESCE(ihc.ihc_created, 0) = 1 AND COALESCE(ihc.archived, 0) = 0 AND COALESCE(ihc.ihc_saved, 0) = 0)")
        elif ihc_status == "SAVED_UNARCHIVED":
            conditions.append("(COALESCE(ihc.ihc_created, 0) = 1 AND COALESCE(ihc.archived, 0) = 0 AND COALESCE(ihc.ihc_saved, 0) = 1)")
        elif ihc_status == "REARCHIVE":
            conditions.append("(COALESCE(ihc.ihc_created, 0) = 1 AND COALESCE(ihc.archived, 0) = 2)")
        elif ihc_status == "CREATED_UNARCHIVED":
            conditions.append("(COALESCE(ihc.ihc_created, 0) = 1 AND COALESCE(ihc.archived, 0) IN (0, 2))")
        elif ihc_status == "ARCHIVED":
            conditions.append("(COALESCE(ihc.ihc_created, 0) = 1 AND COALESCE(ihc.archived, 0) = 1)")

    _append_keyword_filter(conditions, values, keyword=query_params.get("keyword", ""), full_fields=True, alias="p", ihc_alias="ihc")

    # 6. Dedicated pathology diagnosis filter (matches primary and/or IHC diagnosis)
    diag_kw = str(query_params.get("pathology_diag", "") or "").strip()
    if diag_kw:
        diag_like = f"%{diag_kw}%"
        conditions.append("(COALESCE(p.pathology_diag, '') LIKE ? OR COALESCE(ihc.pathology_diag, '') LIKE ?)")
        values.extend([diag_like, diag_like])

    name = str(query_params.get("name", "") or "").strip()
    if name:
        conditions.append("COALESCE(p.name, '') LIKE ?")
        values.append(f"%{name}%")

    pathology_no = str(query_params.get("pathology_no", "") or "").strip()
    if pathology_no:
        conditions.append("COALESCE(p.pathology_no, '') LIKE ?")
        values.append(f"%{pathology_no}%")

    inpatient_no = str(query_params.get("inpatient_no", "") or "").strip()
    if inpatient_no:
        conditions.append("COALESCE(p.inpatient_no, '') LIKE ?")
        values.append(f"%{inpatient_no}%")

    outpatient_no = str(query_params.get("outpatient_no", "") or "").strip()
    if outpatient_no:
        conditions.append("COALESCE(p.outpatient_no, '') LIKE ?")
        values.append(f"%{outpatient_no}%")

    sql = """
        SELECT p.*,
               ihc.ihc_created AS ihc_created,
               ihc.ihc_saved AS ihc_saved,
               ihc.ihc_dir AS ihc_dir,
               ihc.ihc_doc_path AS ihc_doc_path,
               ihc.ihc_photo_dir AS ihc_photo_dir,
               ihc.source_archive_path AS ihc_source_archive_path,
               ihc.source_archive_filename AS ihc_source_archive_filename,
               ihc.report_doctor AS ihc_report_doctor,
               ihc.review_doctor AS ihc_review_doctor,
               ihc.report_date AS ihc_report_date,
               ihc.report_date_raw AS ihc_report_date_raw,
               ihc.ihc_created_date AS ihc_created_date,
               ihc.ihc_created_date_raw AS ihc_created_date_raw,
               ihc.microscopic_desc AS ihc_microscopic_desc,
               ihc.pathology_diag AS ihc_pathology_diag,
               ihc.selected_images AS ihc_selected_images,
               ihc.image_count AS ihc_image_count,
               ihc.biopsy_sites AS ihc_biopsy_sites,
               ihc.archived AS ihc_archived,
               ihc.archive_file AS ihc_archive_file,
               ihc.doc_sync_meta AS ihc_doc_sync_meta
        FROM patients p
        LEFT JOIN ihc_reports ihc ON p.pathology_no = ihc.pathology_no
    """
    if conditions:
        sql += " WHERE " + " AND ".join(conditions)
    sql += " ORDER BY p.created_at DESC, p.pathology_no DESC"
    if limit is not None and int(limit) > 0:
        sql += f" LIMIT {int(limit)}"

    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute(sql, values)
        rows = cursor.fetchall()
        return [_extract_joined_ihc_dict(patient_row_to_dict(r)) for r in rows]


def _query_output_patients(db_path, base_conditions, prefix=None, today_only=False, today_str=None,
                           prefixes=None, report_start_date=None, report_end_date=None,
                           sub_start_date=None, sub_end_date=None,
                           review_start_date=None, review_end_date=None):
    """Shared helper for querying archived output lists with date-range and prefix filters."""
    if not today_str:
        today_str = datetime.now().strftime("%Y-%m-%d")

    conditions = list(base_conditions)
    values = []

    _append_prefix_filter(conditions, values, prefix=prefix, prefixes=prefixes)

    if today_only:
        _append_date_filter(conditions, values, REP_DATE_EXPR, single_date=today_str)
    else:
        _append_date_filter(conditions, values, REP_DATE_EXPR, start_date=report_start_date, end_date=report_end_date)
        _append_date_filter(conditions, values, SUB_DATE_EXPR, start_date=sub_start_date, end_date=sub_end_date)
        _append_date_filter(
            conditions,
            values,
            "COALESCE(NULLIF(review_completed_date_raw, ''), '')",
            start_date=review_start_date,
            end_date=review_end_date
        )

    sql = "SELECT * FROM patients WHERE " + " AND ".join(conditions) + " ORDER BY pathology_no DESC"
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute(sql, values)
        return [patient_row_to_dict(r) for r in cursor.fetchall()]


def get_output_regular_patients(db_path, prefix=None, today_only=False, today_str=None,
                                prefixes=None, report_start_date=None, report_end_date=None,
                                sub_start_date=None, sub_end_date=None, include_rearchive=True):
    """
    Retrieve archived regular patients (List 1 in Report Output).
    archived in (1, 2) (or strictly archived = 1 when include_rearchive=False)
    AND not pending review / not recut (IHC-only patients follow regular flow).
    """
    arch_cond = "archived IN (1, 2)" if include_rearchive else "archived = 1"
    base_conditions = [
        arch_cond,
        "is_pending_review = 0",
        "is_needs_recut = 0",
        "(review_status IS NULL OR review_status IN ('', '无', '未审核', '已制作', '免疫组化'))"
    ]
    return _query_output_patients(
        db_path, base_conditions, prefix=prefix, today_only=today_only, today_str=today_str,
        prefixes=prefixes, report_start_date=report_start_date, report_end_date=report_end_date,
        sub_start_date=sub_start_date, sub_end_date=sub_end_date
    )


def get_output_special_approved_patients(db_path, prefix=None, today_only=False, today_str=None,
                                         prefixes=None, report_start_date=None, report_end_date=None,
                                         sub_start_date=None, sub_end_date=None,
                                         review_start_date=None, review_end_date=None,
                                         include_rearchive=True):
    """
    Retrieve archived approved special patients (List 2 in Report Output).
    archived in (1, 2) (or strictly archived = 1 when include_rearchive=False) AND review_status == '完成审核'.
    """
    arch_cond = "archived IN (1, 2)" if include_rearchive else "archived = 1"
    base_conditions = [
        arch_cond,
        "review_status = '完成审核'"
    ]
    return _query_output_patients(
        db_path, base_conditions, prefix=prefix, today_only=today_only, today_str=today_str,
        prefixes=prefixes, report_start_date=report_start_date, report_end_date=report_end_date,
        sub_start_date=sub_start_date, sub_end_date=sub_end_date,
        review_start_date=review_start_date, review_end_date=review_end_date
    )


def get_output_ihc_patients(db_path, prefix=None, today_only=False, today_str=None,
                            prefixes=None, report_start_date=None, report_end_date=None,
                            sub_start_date=None, sub_end_date=None,
                            ihc_created_start_date=None, ihc_created_end_date=None,
                            include_rearchive=True):
    """
    Retrieve archived independent IHC reports (List 3 in Report Output).
    """
    if not today_str:
        today_str = datetime.now().strftime("%Y-%m-%d")

    conditions = ["ihc.archived IN (1, 2)" if include_rearchive else "ihc.archived = 1"]
    values = []

    if prefixes is not None:
        if "ALL" not in prefixes and "所有" not in prefixes:
            prefix_conds = []
            for pfx in prefixes:
                pfx_clean = str(pfx).strip().upper()
                if pfx_clean in ("", "NONE", "普通", "无前缀"):
                    prefix_conds.append("(p.prefix = '' OR p.prefix IS NULL)")
                else:
                    prefix_conds.append("UPPER(p.prefix) = ?")
                    values.append(pfx_clean)
            if prefix_conds:
                conditions.append("(" + " OR ".join(prefix_conds) + ")")
            else:
                conditions.append("1 = 0")
    else:
        pfx_val = str(prefix or "").strip().upper()
        if pfx_val and pfx_val not in ("ALL", "所有"):
            if pfx_val in ("NONE", "普通", "无前缀"):
                conditions.append("(p.prefix = '' OR p.prefix IS NULL)")
            else:
                conditions.append("UPPER(p.prefix) = ?")
                values.append(pfx_val)

    ihc_rep_expr = "COALESCE(NULLIF(ihc.report_date_raw, ''), NULLIF(p.report_date_raw, ''), substr(p.created_at, 1, 10))"
    p_sub_expr = "COALESCE(NULLIF(p.submission_date_raw, ''), NULLIF(p.report_date_raw, ''), substr(p.created_at, 1, 10))"
    ihc_gen_expr = "COALESCE(NULLIF(ihc.ihc_created_date_raw, ''), NULLIF(substr(ihc.created_at, 1, 10), ''), '')"
    if today_only:
        _append_date_filter(conditions, values, ihc_rep_expr, single_date=today_str)
    else:
        _append_date_filter(conditions, values, ihc_rep_expr, start_date=report_start_date, end_date=report_end_date)
        _append_date_filter(conditions, values, p_sub_expr, start_date=sub_start_date, end_date=sub_end_date)
        _append_date_filter(conditions, values, ihc_gen_expr, start_date=ihc_created_start_date, end_date=ihc_created_end_date)

    sql = """
        SELECT p.*,
               ihc.ihc_created AS ihc_created,
               ihc.ihc_saved AS ihc_saved,
               ihc.ihc_dir AS ihc_dir,
               ihc.ihc_doc_path AS ihc_doc_path,
               ihc.ihc_photo_dir AS ihc_photo_dir,
               ihc.source_archive_path AS ihc_source_archive_path,
               ihc.source_archive_filename AS ihc_source_archive_filename,
               ihc.report_doctor AS ihc_report_doctor,
               ihc.review_doctor AS ihc_review_doctor,
               ihc.report_date AS ihc_report_date,
               ihc.report_date_raw AS ihc_report_date_raw,
               ihc.ihc_created_date AS ihc_created_date,
               ihc.ihc_created_date_raw AS ihc_created_date_raw,
               ihc.microscopic_desc AS ihc_microscopic_desc,
               ihc.pathology_diag AS ihc_pathology_diag,
               ihc.selected_images AS ihc_selected_images,
               ihc.image_count AS ihc_image_count,
               ihc.biopsy_sites AS ihc_biopsy_sites,
               ihc.archived AS ihc_archived,
               ihc.archive_file AS ihc_archive_file,
               ihc.doc_sync_meta AS ihc_doc_sync_meta
        FROM patients p
        INNER JOIN ihc_reports ihc ON p.pathology_no = ihc.pathology_no
        WHERE """ + " AND ".join(conditions) + " ORDER BY p.pathology_no DESC"

    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute(sql, values)
        rows = cursor.fetchall()
        results = []
        for r in rows:
            d = _extract_joined_ihc_dict(patient_row_to_dict(r))
            ihc = d["ihc_report"]
            d["report_kind"] = "ihc"
            d["report_doctor"] = ihc.get("report_doctor") or d.get("report_doctor", "")
            d["review_doctor"] = ihc.get("review_doctor") or d.get("review_doctor", "")
            d["report_date"] = ihc.get("report_date") or d.get("report_date", "")
            d["report_date_raw"] = ihc.get("report_date_raw") or d.get("report_date_raw", "")
            d["ihc_created_date"] = ihc.get("ihc_created_date", "")
            d["ihc_created_date_raw"] = ihc.get("ihc_created_date_raw", "")
            d["microscopic_desc"] = ihc.get("microscopic_desc", "")
            d["pathology_diag"] = ihc.get("pathology_diag") or d.get("pathology_diag", "")
            d["final_report_path"] = ihc.get("ihc_doc_path", "")
            d["archive_dir"] = ihc.get("archive_file", "")
            d["archived"] = ihc.get("archived", 0)
            results.append(d)
        return results

def revoke_patient_archive_db(db_path, pathology_no):
    """Revoke archive status for a patient in database."""
    p_no = pathology_no.strip().upper()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE patients SET
                archived = 0,
                archive_dir = '',
                updated_at = ?
            WHERE pathology_no = ?
        """, (now_str, p_no))
        conn.commit()
    return get_patient(db_path, p_no)

def revoke_patient_approval_db(db_path, pathology_no):
    """Revoke approval status for a special patient in database, returning to original pending/recut queue."""
    p_no = pathology_no.strip().upper()
    existing = get_patient(db_path, p_no)
    if not existing:
        return None

    is_ihc = (existing.get("is_needs_ihc") == 1)
    from_st = str(existing.get("approved_from_status") or "").strip()
    if from_st:
        is_pending = 1 if ("待审核" in from_st) else 0
        is_recut = 1 if ("重切" in from_st) else 0
        if not is_pending and not is_recut:
            is_pending = 1
    else:
        is_recut = 1 if (existing.get("is_needs_recut") == 1) else 0
        is_pending = 1 if (existing.get("is_pending_review") == 1 or not is_recut) else 0

    new_status = build_review_status(bool(is_pending), is_ihc, bool(is_recut), fallback="待审核")

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE patients SET
                review_status = ?,
                is_pending_review = ?,
                is_needs_recut = ?,
                review_completed_date = '',
                review_completed_date_raw = '',
                approved_from_status = '',
                updated_at = ?
            WHERE pathology_no = ?
        """, (new_status, is_pending, is_recut, now_str, p_no))
        conn.commit()
    return get_patient(db_path, p_no)

def get_patients_for_signing_sheet(db_path, start_date=None, end_date=None, prefixes=None,
                                   report_start_date=None, report_end_date=None):
    """
    Retrieve patients for signing sheet based on submission/report date ranges and prefixes.
    Does not depend on archive or review status.
    """
    conditions = []
    values = []

    _append_date_filter(conditions, values, SUB_DATE_EXPR, start_date=start_date, end_date=end_date)
    _append_date_filter(conditions, values, REP_DATE_EXPR, start_date=report_start_date, end_date=report_end_date)
    _append_prefix_filter(conditions, values, prefixes=prefixes)

    sql = "SELECT * FROM patients"
    if conditions:
        sql += " WHERE " + " AND ".join(conditions)
    sql += " ORDER BY pathology_no ASC"

    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute(sql, values)
        return [patient_row_to_dict(r) for r in cursor.fetchall()]


def _query_batch_archivable_patients(db_path, today_only=True, today_str=None):
    """
    Shared query for batch-archivable patients: saved unarchived (0) or needs-rearchive (2) reports
    whose review is completed or not pending/recut.
    """
    conditions = [
        "archived IN (0, 2)",
        "final_report_path IS NOT NULL",
        "TRIM(final_report_path) != ''",
        "("
        "review_status = '完成审核' "
        "OR ("
        "is_pending_review = 0 AND is_needs_recut = 0 "
        "AND (review_status IS NULL OR (review_status NOT LIKE '%待审核%' AND review_status NOT LIKE '%重切%'))"
        ")"
        ")"
    ]
    values = []
    if today_only:
        if not today_str:
            today_str = datetime.now().strftime("%Y-%m-%d")
        conditions.append(f"({REP_DATE_EXPR} = ?)")
        values.append(today_str)

    sql = "SELECT * FROM patients WHERE " + " AND ".join(conditions) + " ORDER BY pathology_no ASC"

    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute(sql, values)
        return [patient_row_to_dict(r) for r in cursor.fetchall()]


def get_today_batch_archivable_patients(db_path, today_str=None):
    """
    Retrieve patients with today's report date that have a saved report not yet archived
    (includes regular reports, IHC-only reports, and approved reports; excludes pending review / recut).
    """
    return _query_batch_archivable_patients(db_path, today_only=True, today_str=today_str)


def get_all_batch_archivable_patients(db_path):
    """
    Retrieve all patients across all dates that have a saved archivable report
    (saved unarchived regular/IHC-only reports, approved unarchived review/recut reports, and modified re-archive reports).
    """
    return _query_batch_archivable_patients(db_path, today_only=False)
