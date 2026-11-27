"""Import bibliographic exports and persist screening tasks in SQLite."""
import codecs
import csv
import io
import json
import re
import sqlite3
import unicodedata
from collections import Counter
from pathlib import Path


DEFAULT_MODEL = "deepseek-flash"
LABELS = {"pending": "待筛选", "include": "符合", "review": "待复核",
          "exclude": "不符合", "error": "请求失败"}
DECISIONS = ("include", "review", "exclude")
FIELDS = {
    "title": ("题名", "Article Title", "TI", "Title", "Document Title", "篇名", "标题", "文献标题", "论文标题"),
    "abstract": ("摘要", "Abstract", "AB", "Abstract Note", "Abstracts", "英文摘要", "中文摘要"),
    "doi": ("DOI", "DI", "Digital Object Identifier"),
    "uid": ("入藏号", "UT", "UT (Unique WOS ID)", "Accession Number", "EID", "WOS ID"),
    "year": ("年份", "PY", "Publication Year", "Year", "Year Published", "出版年", "发表年份"),
    "journal": ("期刊", "SO", "Source Title", "Publication Title", "Journal", "Journal Title", "来源出版物"),
    "authors": ("作者", "AU", "Authors", "Author Full Names", "Author", "AF"),
}


def connect(path):
    db = sqlite3.connect(path, timeout=15)
    db.row_factory = sqlite3.Row
    db.execute("PRAGMA foreign_keys=ON")
    return db


def initialize(db):
    db.execute("PRAGMA journal_mode=WAL")
    db.executescript("""
        CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS jobs(
            id INTEGER PRIMARY KEY, name TEXT NOT NULL, criteria TEXT NOT NULL DEFAULT '',
            metrics TEXT NOT NULL DEFAULT '', query TEXT NOT NULL DEFAULT '',
            model TEXT NOT NULL, locked INTEGER NOT NULL DEFAULT 0);
        CREATE TABLE IF NOT EXISTS papers(
            id INTEGER PRIMARY KEY, job INTEGER NOT NULL REFERENCES jobs(id),
            title TEXT NOT NULL, abstract TEXT NOT NULL, doi TEXT NOT NULL, uid TEXT NOT NULL,
            year TEXT NOT NULL, journal TEXT NOT NULL, authors TEXT NOT NULL, title_key TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'pending', result TEXT NOT NULL DEFAULT '{}',
            error TEXT NOT NULL DEFAULT '');
        CREATE INDEX IF NOT EXISTS papers_doi ON papers(job,doi);
        CREATE INDEX IF NOT EXISTS papers_uid ON papers(job,uid);
        CREATE INDEX IF NOT EXISTS papers_title ON papers(job,title_key);
        CREATE INDEX IF NOT EXISTS papers_state ON papers(job,status,id);
        CREATE TABLE IF NOT EXISTS origins(
            paper INTEGER NOT NULL REFERENCES papers(id), filename TEXT NOT NULL,
            record INTEGER NOT NULL, PRIMARY KEY(paper,filename,record));
        CREATE TABLE IF NOT EXISTS excel_origins(
            paper INTEGER NOT NULL REFERENCES papers(id), filename TEXT NOT NULL,
            sheet TEXT NOT NULL, row_number INTEGER NOT NULL,
            PRIMARY KEY(paper,filename,sheet,row_number));
        CREATE TABLE IF NOT EXISTS translations(
            paper INTEGER PRIMARY KEY REFERENCES papers(id) ON DELETE CASCADE,
            title_zh TEXT NOT NULL, abstract_zh TEXT NOT NULL);
        CREATE TRIGGER IF NOT EXISTS invalidate_translation AFTER UPDATE OF title,abstract ON papers
            WHEN OLD.title != NEW.title OR OLD.abstract != NEW.abstract
            BEGIN DELETE FROM translations WHERE paper=NEW.id; END;
        CREATE TRIGGER IF NOT EXISTS remove_paper_sources BEFORE DELETE ON papers BEGIN
            DELETE FROM origins WHERE paper=OLD.id;
            DELETE FROM excel_origins WHERE paper=OLD.id;
        END;
    """)
    with db:
        columns = {r[1] for r in db.execute("PRAGMA table_info(papers)")}
        if "starred" not in columns:
            db.execute("ALTER TABLE papers ADD COLUMN starred INTEGER NOT NULL DEFAULT 0 CHECK(starred IN (0,1))")
        if "manual_status" not in columns:
            db.execute("""ALTER TABLE papers ADD COLUMN manual_status TEXT
                CHECK(manual_status IN ('include','review','exclude'))""")
        db.execute("""CREATE VIEW IF NOT EXISTS reviewed_papers AS SELECT papers.*,
            COALESCE(manual_status,status) AS effective_status FROM papers""")


def new_job(db, name):
    with db:
        return db.execute("INSERT INTO jobs(name,model) VALUES(?,?)", (name, DEFAULT_MODEL)).lastrowid


def delete_job(db, job):
    with db:
        db.execute("DELETE FROM papers WHERE job=?", (job,))
        db.execute("DELETE FROM jobs WHERE id=?", (job,))
        next_job = db.execute("SELECT max(id) FROM jobs").fetchone()[0]
        if next_job is None:
            next_job = db.execute("INSERT INTO jobs(name,model) VALUES(?,?)", ("新任务", DEFAULT_MODEL)).lastrowid
        db.execute("INSERT OR REPLACE INTO settings VALUES('last_job',?)", (str(next_job),))
    return next_job


def normalized(s):
    return " ".join(unicodedata.normalize("NFKC", s).casefold().split())


def match_headers(headers):
    indexed = {normalized(h): i for i, h in enumerate(headers)}
    return {key: next((indexed[normalized(a)] for a in aliases if normalized(a) in indexed), None)
            for key, aliases in FIELDS.items()}


def has_required_headers(mapping):
    return mapping.get("abstract") is not None and any(mapping.get(k) is not None for k in ("title", "doi", "uid"))


def read_csv(path):
    raw = Path(path).read_bytes()
    if raw.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        content = raw.decode("utf-16")
    else:
        for encoding in ("utf-8-sig", "gb18030", "cp1252"):
            try:
                content = raw.decode(encoding)
                break
            except UnicodeDecodeError:
                continue
        else:
            raise ValueError("无法识别文件编码，请另存为 UTF-8 CSV。")
    lines = content.lstrip("\ufeff").splitlines(keepends=True)
    while lines and not lines[0].strip():
        lines.pop(0)
    if not lines:
        raise ValueError("文件为空。")
    sep = None
    if re.fullmatch(r"sep=([,;\t])", lines[0].rstrip("\r\n"), re.I):
        sep = lines.pop(0).rstrip("\r\n")[-1]
    if not lines:
        raise ValueError("文件缺少表头。")
    # Determine the delimiter from the header only. Abstracts often contain punctuation.
    sep = sep or max((",", "\t", ";"), key=lambda d: len(next(csv.reader([lines[0]], delimiter=d))))
    csv.field_size_limit(8 * 1024 * 1024)
    try:
        reader = csv.reader(io.StringIO("".join(lines), newline=""), delimiter=sep, strict=True)
        headers = [h.strip() for h in next(reader)]
        rows = [r for r in reader if any(v.strip() for v in r)]
    except csv.Error as exc:
        raise ValueError(f"CSV 引号或分隔符有误（第 {reader.line_num} 行附近）：{exc}") from exc
    if any(len(r) > len(headers) for r in rows):
        raise ValueError("有数据行比表头多出字段。请检查含逗号的摘要是否已用双引号包围。")
    return headers, rows


def norm_doi(s):
    return re.sub(r"^(?:https?://(?:dx\.)?doi\.org/|doi\s*:\s*)", "", s.strip(), flags=re.I).casefold()


def locate(db, job, p, title_key):
    for field in ("doi", "uid"):
        if p[field]:
            by_id = db.execute(f"SELECT * FROM papers WHERE job=? AND {field}=?",
                               (job, p[field])).fetchone()
            if by_id:
                return by_id
    if not title_key:
        return None
    candidates = db.execute("SELECT * FROM papers WHERE job=? AND title_key=?", (job, title_key))
    matches = [r for r in candidates if all(not (p[f] and r[f]) or p[f] == r[f]
                                           for f in ("year", "doi", "uid"))]
    return matches[0] if len(matches) == 1 else None


def import_rows(db, job, path, headers, rows, mapping, *, sheet=None):
    """CSV data rows are ordered records; worksheet rows carry their physical row numbers."""
    if not has_required_headers(mapping):
        raise ValueError("请选择摘要列，并至少指定题名、DOI 或入藏号中的一列。")
    counts = Counter()
    filename = str(Path(path).resolve())
    numbered = enumerate(rows, 1) if sheet is None else rows
    with db:
        for index, row in numbered:
            p = {k: row[i].strip() if i is not None and i < len(row) else "" for k, i in mapping.items()}
            for k, v in p.items():
                if v.casefold() in ("n/a", "na", "nan", "[no abstract available]", "无摘要", "null"):
                    p[k] = ""
            p["doi"] = norm_doi(p["doi"])
            p["uid"] = p["uid"].upper()
            if not any(p[k] for k in ("title", "doi", "uid")):
                counts["skipped"] += 1
                continue
            title_key = normalized(p["title"])
            old = locate(db, job, p, title_key)
            if old:
                paper = old["id"]
                counts["duplicates"] += 1
                merged = {k: old[k] or p[k] for k in FIELDS}
                # A previously absent abstract or other evidence can change the decision.
                evidence_changed = any(merged[k] != old[k] for k in ("abstract","title","year","journal","authors","doi","uid"))
                if evidence_changed:
                    db.execute("""UPDATE papers SET title=:title, abstract=:abstract, doi=:doi,
                        uid=:uid, year=:year, journal=:journal, authors=:authors, title_key=:key,
                        status='pending', result='{}', error='' WHERE id=:paper""",
                               dict(merged, key=normalized(merged["title"]), paper=paper))
                    counts["updated"] += 1
            else:
                paper = db.execute("""INSERT INTO papers(job,title,abstract,doi,uid,year,journal,authors,title_key)
                    VALUES(:job,:title,:abstract,:doi,:uid,:year,:journal,:authors,:key)""",
                                   dict(p, job=job, key=title_key)).lastrowid
                counts["added"] += 1
            if sheet is None:
                db.execute("INSERT OR IGNORE INTO origins VALUES(?,?,?)", (paper, filename, index))
            else:
                db.execute("INSERT OR IGNORE INTO excel_origins VALUES(?,?,?,?)", (paper, filename, sheet, index))
    return counts


def metrics_list(raw):
    return list(dict.fromkeys(x.strip() for x in raw.splitlines() if x.strip()))


def counts_for(db, job):
    return Counter({r[0]: r[1] for r in db.execute(
        "SELECT effective_status, count(*) FROM reviewed_papers WHERE job=? GROUP BY effective_status", (job,))})


def sources_for(db, paper):
    rows = db.execute("""SELECT filename, '' AS sheet, record AS pos FROM origins WHERE paper=?
        UNION ALL SELECT filename,sheet,row_number FROM excel_origins WHERE paper=?
        ORDER BY filename,sheet,pos""", (paper, paper))
    return "\n".join(f"{path}  [{sheet} · 第 {pos} 行]" if sheet else f"{path}  [记录 {pos}]"
                     for path, sheet, pos in rows)


def save_result(db, paper, result):
    with db:
        db.execute("UPDATE papers SET status=?, result=?, error='' WHERE id=?",
                   (result["decision"], json.dumps(result, ensure_ascii=False), paper))


def save_translation(db, paper, title, abstract, translated):
    """A response can arrive after a later import has filled in a missing field."""
    with db:
        written = db.execute("""INSERT INTO translations(paper,title_zh,abstract_zh)
            SELECT id,?,? FROM papers WHERE id=? AND title=? AND abstract=?
            ON CONFLICT(paper) DO UPDATE SET title_zh=excluded.title_zh, abstract_zh=excluded.abstract_zh""",
            (translated["title"], translated["abstract"], paper, title, abstract))
        return written.rowcount == 1
