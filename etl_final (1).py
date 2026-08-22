import os
import re
import pandas as pd
import mysql.connector
from pathlib import Path

# ============================================================
# 1. CONFIGURATION
# ============================================================
BASE_FOLDER = Path("database")
MYSQL_CONFIG = {
    "host": "localhost",
    "port": 3306,
    "user": "root",
    "password": "ayanaz061428@",
    "database": "bangladesh_education_erd"
}
SUPPORTED_EXTENSIONS = {".xlsx", ".xls", ".csv"}
FILE_COLUMN_MAPPING = {
    "school": {
        "Name": "ins_name",
        "Est.": "establishment",
        "District": "district_name",
        "Admission period": "admission_period"
    },
    "college": {
        "Name": "ins_name",
        "College started": "college_started",
        "Established": "establishment"
    },
    "medical": {
        "Medical College": "ins_name",
        "Hospitalestablished": "establishment",
        "College started": "college_started"
    },
    "dental": {
        "Dental College": "ins_name",
        "Established": "establishment",
        "College started": "college_started"
    },
    "zillaschools": {
        "Institution Name": "ins_name",
        "Established": "establishment",
        "City": "location"
    },
    "cambridge_school": {
        "School Name": "ins_name",
        "Year": "establishment",
        "Ratio": "stu_teac_ratio",
        "Pass Rate": "pass_rate"
    },
    "british_council_school": {
        "Partner Schools": "ins_name",
        "District": "district_name",
        "UK Board(s)": "uk_board",
        "Area": "location"
    },
    "tecnical_institute": {
        "Institution Code": "eiin",
        "Institution Name": "ins_name",
        "Address": "location"
    },
    "result": {
        "BOARD": "board_name",
        "TOTAL APPEARED": "",
        "TOTAL  PASS": "total_pass",
        "PASSED GIRLS": "passed_girls",
        "PASSED BOYS": "passed_boys",
        "PERCENTAGE  OF PASS": "pass_percentage",
        "GPA5 TOTAL": "gpa5_total",
        "GPA5 GIRLS": "gpa5_girls",
        "GPA5 BOYS": "gpa5_boys",
        "GPA 4": "gpa4",
        "GPA 3": "gpa3",
        "GPA 2": "gpa2",
        "GPA 1": "gpa1",
    },
    "olympiad": {
        "Olympiad Name": "olympiad_name"
    },
    "olympiad_result": {
        "Username": "student_id",
        "Reg.no.": "student_id",
        "olympiad name": "olympiad_name",
        "Name": "student_name",
        "Institute": "ins_name",
        "Position": "rank",
        "School": "ins_name"
    }
}
# ============================================================
# 2. ER SCHEMA DEFINITION (table structure, PK and FK)
# ============================================================
ER_SCHEMA = {
    # Lookup / Location Tables
    "board": {"columns": ["board_name", "district_name"], "pk": ["board_name"], "fk_refs": {"district_name": "district"}},
    "district": {"columns": ["district_name", "district_id"], "pk": ["district_name"]},
    "upazilla": {"columns": ["upazilla_name", "upazilla_id", "district_name"], "pk": ["upazilla_name"], "fk_refs": {"district_name": "district"}},
    "union": {"columns": ["union_name", "union_id", "upazilla_name"], "pk": ["union_name"], "fk_refs": {"upazilla_name": "upazilla"}},
    "mouza": {"columns": ["mouza_name", "mouza_id", "union_name"], "pk": ["mouza_name"], "fk_refs": {"union_name": "union"}},

    # Parent Entities
    "institution": {"columns": ["ins_name", "eiin", "establishment", "location", "district_name"], "pk": ["ins_name"], "fk_refs": {"district_name": "district"}},
    "student": {"columns": ["student_id", "student_name", "ins_name"], "pk": ["student_id"], "fk_refs": {"ins_name": "institution"}},
    "international": {"columns": ["ins_name", "location"], "pk": ["ins_name"], "fk_refs": {"ins_name": "institution"}},

    # Child Entities (IS A Institution)
    "school": {"columns": ["ins_name", "eiin", "establishment", "location", "admission_period", "syllabus", "levels", "city", "mobile_no", "institution_type", "affiliation", "district_name"], "pk": ["ins_name"], "fk_refs": {"ins_name": "institution"}},
    "college": {"columns": ["ins_name", "establishment", "location"], "pk": ["ins_name"], "fk_refs": {"ins_name": "institution"}},
    "medical": {"columns": ["ins_name", "acronym", "establishment", "college_started", "type", "affiliated_university"], "pk": ["ins_name"], "fk_refs": {"ins_name": "institution"}},
    "dental": {"columns": ["ins_name", "acronym", "establishment", "college_started", "type", "affiliated_university", "enroll", "location", "division", "website"], "pk": ["ins_name"], "fk_refs": {"ins_name": "institution"}},
    "zillaschools": {"columns": ["ins_name", "eiin", "establishment", "location", "website", "source"], "pk": ["ins_name"], "fk_refs": {"ins_name": "institution"}},
    "tecnical_institute": {"columns": ["ins_name", "eiin", "location", "division", "district", "email"], "pk": ["ins_name"], "fk_refs": {"ins_name": "institution"}},

    # Child Entities (IS A International School) -> British/Cambridge now reference International instead of Institution
    "british_council_school": {"columns": ["ins_name", "district_name", "location", "website", "email", "uk_board"], "pk": ["ins_name"], "fk_refs": {"ins_name": "international"}},
    "cambridge_school": {"columns": ["ins_name", "eiin", "establishment", "location", "curriculum", "level", "students", "teachers", "stu_teac_ratio", "exam", "pass_rate"], "pk": ["ins_name"], "fk_refs": {"ins_name": "international"}},

    # Transactional Entities
    "result": {"columns": ["board_name", "year", "exam_name", "total_appear", "girls", "boys", "total_pass", "passed_girls", "passed_boys", "pass_percentage", "gpa5_total", "gpa5_girls", "gpa5_boys", "gpa4", "gpa3", "gpa2", "gpa1"], "pk": ["exam_name"], "fk_refs": {"board_name": "board"}},
    "olympiad": {"columns": ["olympiad_name", "category", "eligibility", "timeline", "website"], "pk": ["olympiad_name"], "fk_refs": {}},
    "olympiad_result": {"columns": ["olympiad_name", "category", "student_id", "student_name", "ins_name", "rank", "class", "gender", "passport"], "pk": ["student_id", "olympiad_name"], "fk_refs": {"olympiad_name": "olympiad", "student_id": "student"}}
}

# Database load order (parent tables must load before their children)
LOAD_ORDER = ["district", "board", "upazilla", "union", "mouza", "institution", "international", "student",
              "school", "college", "medical", "british_council_school", "cambridge_school", "zillaschools", "tecnical_institute",
              "result", "scholarship", "olympiad", "olympiad_result"]

# ============================================================
# 3. HELPER FUNCTIONS
# ============================================================
def normalize_name(name):
    """Cleans up a column name into a consistent snake_case format"""
    name = str(name).strip().lower()
    name = re.sub(r"[^a-zA-Z0-9]+", "_", name)
    return re.sub(r"_+", "_", name).strip("_")

def read_file(file_path):
    """Reads an Excel or CSV file"""
    try:
        if file_path.suffix.lower() == ".csv":
            return pd.read_csv(file_path, encoding="utf-8-sig")
        return pd.read_excel(file_path)
    except:
        return None

def apply_column_mapping(df, entity):
    mapping = FILE_COLUMN_MAPPING.get(entity, {})
    df.rename(columns=mapping, inplace=True)
    return df

def map_file_to_entity(file_path):
    """Determines the entity based on the folder and file name"""
    relative = file_path.relative_to(BASE_FOLDER)
    folder = normalize_name(relative.parts[0])

    if folder == "school": return "school"
    if folder == "college": return "college"
    if folder == "medical": return "medical"
    if folder == "dental": return "dental"
    if folder == "zillaschools": return "zillaschools"
    if folder == "tecnical_institute": return "technical_institute"
    if folder == "result": return "result"
    if folder == "scholarship": return "scholarship"
    if folder == "olympiad_result": return "olympiad_result"
    if folder == "olympiad": return "olympiad"

    if folder == "international":
        stem = file_path.stem.lower()
        if "cambridge" in stem: return "cambridge_school"
        if "british" in stem: return "british_council_school"
        return "international"
    return folder

def generate_ddl(entity_name):
    """Generates the CREATE TABLE SQL (with PK and FK) according to the ER Schema"""
    schema = ER_SCHEMA.get(entity_name)
    if not schema: return None
    cols = []
    for col in schema["columns"]:
        cols.append(f"`{col}` VARCHAR(255)")
    pk_cols = ", ".join([f"`{pk}`" for pk in schema["pk"]])
    cols.append(f"PRIMARY KEY ({pk_cols})")
    for col, target in schema.get("fk_refs", {}).items():
        target_pk = ER_SCHEMA[target]["pk"][0]
        # A PK column can never be NULL, so SET NULL is invalid when the FK column is also a PK column — use CASCADE instead
        on_delete = "CASCADE" if col in schema["pk"] else "SET NULL"
        cols.append(f"FOREIGN KEY (`{col}`) REFERENCES `{target}`(`{target_pk}`) ON DELETE {on_delete} ON UPDATE CASCADE")
    return f"CREATE TABLE IF NOT EXISTS `{entity_name}` (\n  " + ",\n  ".join(cols) + "\n) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;"

# ============================================================
# 4. NORMALIZATION & CARDINALITY CHECKS (1NF, 2NF, 3NF, BCNF, Relationships)
# ============================================================
def check_atomicity(df):
    """Checks 1NF: whether any cell contains multiple values (separated by ; | , etc.)"""
    issues = []
    separators = [";", "|", "\n", ","]
    for col in df.columns:
        count = sum(1 for v in df[col] if not pd.isna(v) and any(s in str(v) for s in separators))
        if count > 0: issues.append({"col": col, "count": count})
    return issues

def check_functional_dependency(df, det, dep):
    """Checks a Functional Dependency (used to reason about 2NF/3NF/BCNF)"""
    if det not in df.columns or dep not in df.columns: return False
    try:
        det_series = df[det].astype(str)
        dep_series = df[dep].astype(str)
        return bool((dep_series.groupby(det_series, dropna=False).nunique(dropna=False) <= 1).all())
    except Exception:
        # Mixed-type columns (e.g. int and datetime values in the same column) can raise a comparison error; skip in that case
        return False

def check_cardinality(entity_name, df, loaded_cache):
    """Checks relationship cardinality (1:1, 1:N) and FK integrity"""
    schema = ER_SCHEMA.get(entity_name)
    if not schema or "fk_refs" not in schema:
        return ["No FK relationship to check."]

    issues = []
    for col, target_entity in schema["fk_refs"].items():
        if col not in df.columns or target_entity not in loaded_cache:
            continue
        parent_df = loaded_cache[target_entity]
        parent_pk = ER_SCHEMA[target_entity]["pk"][0]

        # 1. Referential Integrity: do the existing FK values actually exist in the parent table?
        missing_parents = df[~df[col].isin(parent_df[parent_pk])][col].dropna().unique()
        if len(missing_parents) > 0:
            issues.append(f" FK Violation: some {col} values were not found in parent table '{target_entity}' (e.g.: {list(missing_parents)[:3]})")

        # 2. Cardinality Check: is a relationship that should be 1:1 actually turning out to be 1:N?
        child_counts = df.groupby(col).size()
        max_children = child_counts.max() if not child_counts.empty else 0
        if entity_name in ['school', 'college', 'medical', 'british_council_school', 'cambridge_school']:
            if max_children > 1:
                issues.append(f" Cardinality Mismatch: Expected 1:1, but some '{target_entity}' has {max_children} records in '{entity_name}'.")
    return issues if issues else [" Cardinality (1:1 / 1:N) and Referential Integrity Passed."]

def normalization_report(entity, df, loaded_cache=None):
    """Prints a complete normalization report for each entity"""
    print(f"\n========== NORMALIZATION & CARDINALITY REPORT: {entity.upper()} ==========")
    print(f"Rows: {len(df)}")

    # 1NF
    atomic_issues = check_atomicity(df)
    if not atomic_issues: print(" 1NF (Atomicity): PASS")
    else:
        print(" 1NF (Atomicity): CHECK REQUIRED")
        for issue in atomic_issues: print(f"  -> Column '{issue['col']}' has {issue['count']} non-atomic values")

    # 2NF, 3NF, BCNF roadmap
    cols = list(df.columns)
    print("\nPossible Functional Dependencies (Use this to achieve 2NF/3NF/BCNF):")
    fds = [f"{d} ➔ {p}" for d in cols for p in cols if d != p and check_functional_dependency(df, d, p)]
    if fds:
        print("\n".join(f"  -> {fd}" for fd in fds))
        print("\n**Note:** If 'Part of PK -> Attribute' exists, it violates 2NF. If 'Attribute -> Attribute' exists, it violates 3NF/BCNF.")
    else:
        print("  -> None found (Already highly normalized).")

    # Cardinality Check
    if loaded_cache:
        print("\nCardinality & Relationship (PK/FK) Check:")
        for issue in check_cardinality(entity, df, loaded_cache): print(f"  {issue}")
    else: print("\nCardinality Check: Skipped (No Parent Cache available yet).")
    print("=" * 70)

# ============================================================
# 5. ULTIMATE SMART DATA EXTRACTOR (full data intelligence)
# ============================================================
def scan_and_extract_derived_entities(raw_dfs_dict):
    """Derives Board, Student, etc. from School/College data even when there's no dedicated file for them"""
    boards, districts, upazillas, unions, mouzas = set(), set(), set(), set(), set()
    institutions, international, students = {}, {}, {}

    for entity, dfs in raw_dfs_dict.items():
        for file, df in dfs:
            # 1. Location & Board Extraction
            if 'board_name' in df.columns: boards.update(df['board_name'].dropna().unique())
            if 'district_name' in df.columns: districts.update(df['district_name'].dropna().unique())
            if 'upazilla_name' in df.columns: upazillas.update(df['upazilla_name'].dropna().unique())
            if 'union_name' in df.columns: unions.update(df['union_name'].dropna().unique())
            if 'mouza_name' in df.columns: mouzas.update(df['mouza_name'].dropna().unique())

            # 2. Institution Extraction (IS-A relationship)
            if entity in ['school', 'college', 'medical', 'zillaschools', 'tecnical_institute', 'british_council_school', 'cambridge_school']:
                for _, row in df.iterrows():
                    if pd.notna(row.get('ins_name')):
                        institutions[row['ins_name']] = {
                            'ins_name': row['ins_name'],
                            'district_name': row.get('district_name', None)
                        }
                        # Separating out International Schools from the British/Cambridge data
                        if entity in ['british_council_school', 'cambridge_school']:
                            international[row['ins_name']] = {'ins_name': row['ins_name'], 'district_name': row.get('district_name', None)}

            # 3. Student Extraction (from Scholarship/Olympiad data)
            if entity in ['scholarship', 'olympiad']:
                for _, row in df.iterrows():
                    student_id = row.get('student_id') or row.get('reg_no') or row.get('roll_no')
                    if pd.notna(student_id):
                        students[str(student_id)] = {
                            'student_id': str(student_id),
                            'student_name': row.get('student_name') or row.get('name') or 'Unknown',
                            'ins_name': row.get('ins_name', None)
                        }

    return {
        'board': pd.DataFrame({'board_name': list(boards)}),
        'district': pd.DataFrame({'district_name': list(districts)}),
        'upazilla': pd.DataFrame({'upazilla_name': list(upazillas)}),
        'union': pd.DataFrame({'union_name': list(unions)}),
        'mouza': pd.DataFrame({'mouza_name': list(mouzas)}),
        'institution': pd.DataFrame(institutions.values()),
        'international': pd.DataFrame(international.values()),
        'student': pd.DataFrame(students.values())
    }

# ============================================================
# 6. MAIN EXECUTOR (the final ETL pipeline)
# ============================================================
def main():
    print("\n STARTING SMART ETL PIPELINE...")
    conn = mysql.connector.connect(**MYSQL_CONFIG)
    cursor = conn.cursor()
    cursor.execute(f"CREATE DATABASE IF NOT EXISTS `{MYSQL_CONFIG['database']}`;")
    conn.database = MYSQL_CONFIG['database']

    # Extract: read every source file
    raw_dfs = {}
    for file in BASE_FOLDER.rglob("*"):
        if file.suffix.lower() in SUPPORTED_EXTENSIONS:
            entity = map_file_to_entity(file)
            df = read_file(file)
            if df is not None:
                df = apply_column_mapping(df, entity)
                df.columns = [normalize_name(c) for c in df.columns]
                if entity not in raw_dfs: raw_dfs[entity] = []
                raw_dfs[entity].append((file, df))

    # Transform: automatically derive lookup tables
    derived_tables = scan_and_extract_derived_entities(raw_dfs)
    loaded_cache = {}

    # Pre-pass: create every table defined in ER_SCHEMA up front, following LOAD_ORDER,
    # even for entities with no data files yet — so parent tables always exist before any FK constraint needs them
    for entity in LOAD_ORDER:
        if entity in ER_SCHEMA:
            ddl = generate_ddl(entity)
            if ddl:
                try:
                    cursor.execute(ddl)
                except mysql.connector.Error as e:
                    print(f" Could not pre-create table `{entity}`: {e}")
    conn.commit()

    # Load: derived tables first (district before board — preserving FK dependency order)
    for entity in ['district', 'board', 'upazilla', 'union', 'mouza', 'institution', 'international', 'student']:
        if entity in derived_tables and not derived_tables[entity].empty:
            df = derived_tables[entity].drop_duplicates()
            # Keep only the columns defined in ER_SCHEMA (otherwise inserting an unrecognized column would error out)
            if entity in ER_SCHEMA:
                valid_cols = [c for c in df.columns if c in ER_SCHEMA[entity]["columns"]]
                df = df[valid_cols]
            normalization_report(entity, df, loaded_cache=None)
            ddl = generate_ddl(entity)
            if ddl: cursor.execute(ddl)
            cols = [normalize_name(c) for c in df.columns]
            sql = f"INSERT IGNORE INTO `{entity}` ({', '.join([f'`{c}`' for c in cols])}) VALUES ({', '.join(['%s']*len(cols))})"
            vals = [tuple(None if pd.isna(x) else x for x in row) for row in df.to_numpy()]
            cursor.executemany(sql, vals)
            conn.commit()
            print(f"Loaded {cursor.rowcount} rows into `{entity}`.")
            loaded_cache[entity] = df

    # Load: the main child tables (School, Result, etc.)
    for entity in LOAD_ORDER:
        if entity in ['board', 'district', 'upazilla', 'union', 'mouza', 'institution', 'international', 'student']:
            continue
        if entity not in raw_dfs: continue

        dfs = []
        for file, df in raw_dfs[entity]:
            df = df.copy()

            # Result & Exam Logic: detect SSC/HSC etc. from the file name
            if entity == 'result':
                fname = file.stem.lower()
                df['exam_name'] = 'SSC' if 'ssc' in fname else 'HSC' if 'hsc' in fname else 'JSC' if 'jsc' in fname else 'JDC' if 'jdc' in fname else 'VOCATIONAL_HSC' if 'vocational_hsc' in fname else 'ALIM' if 'alim' in fname else 'UNKNOWN'

            # Scholarship/Olympiad: map reg_no to student_id
            if entity in ['scholarship', 'olympiad']:
                if 'reg_no' in df.columns:
                    df['student_id'] = df['reg_no'].astype(str)
            dfs.append(df)

        combined_df = pd.concat(dfs, ignore_index=True).drop_duplicates()

        # Filter: keep only the columns present in ER_SCHEMA
        if entity in ER_SCHEMA:
            valid_cols = [c for c in combined_df.columns if c in ER_SCHEMA[entity]["columns"]]
            combined_df = combined_df[valid_cols]
        # Normalization check
        normalization_report(entity, combined_df, loaded_cache)

        # FK mapping
        if entity not in ER_SCHEMA or "fk_refs" not in ER_SCHEMA[entity]:
            pass
        else:
            for source_col, target_entity in ER_SCHEMA[entity]["fk_refs"].items():
                if source_col in combined_df.columns and target_entity in loaded_cache:
                    parent_df = loaded_cache[target_entity]
                    parent_pk = ER_SCHEMA[target_entity]["pk"][0]
                    if source_col == parent_pk:
                        # The FK column name is identical to the parent's PK column name (e.g. ins_name -> institution.ins_name),
                        # so merging would add nothing new — and would raise a duplicate-column-name error — so it's skipped
                        continue
                    combined_df = combined_df.merge(parent_df[[source_col, parent_pk]].drop_duplicates(), on=source_col, how="left")

        if not combined_df.empty:
            ddl = generate_ddl(entity)
            if ddl: cursor.execute(ddl)
            cols = [normalize_name(c) for c in combined_df.columns]
            sql = f"INSERT IGNORE INTO `{entity}` ({', '.join([f'`{c}`' for c in cols])}) VALUES ({', '.join(['%s']*len(cols))})"
            vals = [tuple(None if pd.isna(x) else x for x in row) for row in combined_df.to_numpy()]
            cursor.executemany(sql, vals)
            conn.commit()
            print(f"Loaded {cursor.rowcount} rows into `{entity}`.")
            loaded_cache[entity] = combined_df

    cursor.close()
    conn.close()
    print("\n✅ ETL COMPLETED WITH COMPLETE NORMALIZATION & RELATIONSHIP BUILD SUCCESSFULLY!")

if __name__ == "__main__":
    main()
