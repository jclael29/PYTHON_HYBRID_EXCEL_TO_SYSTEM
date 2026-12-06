"""Maliliit na helper para sa pagbasa/paglinis ng Excel data."""
import os
import re
import zipfile
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from datetime import datetime, date

from openpyxl.utils import column_index_from_string


def clean(v):
    """Linisin ang value; ginagawang numero ang numeric-looking na text."""
    if v is None:
        return None
    if isinstance(v, str):
        v = v.strip()
        if v == "" or v.startswith("#"):
            return None
        try:
            f = float(v)
            return int(f) if f.is_integer() else f
        except ValueError:
            return v
    return v


def round_nearest_whole(v):
    """Round a numeric grade to the nearest whole number (0.5 rounds up)."""
    v = clean(v)
    if v is None or isinstance(v, bool):
        return v
    try:
        return int(Decimal(str(v)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    except (InvalidOperation, ValueError):
        return v


def clean_text(v):
    """Para sa text na field: hindi ginagawang numero ang text."""
    if v is None:
        return None
    if isinstance(v, str):
        v = v.strip()
        return None if v == "" or v.startswith("#") else v
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return v


def norm_name(s):
    if s is None:
        return ""
    s = re.sub(r"[^\w ]", " ", str(s).upper().replace("_", " "))
    return re.sub(r"\s+", " ", s).strip()


def norm_lrn(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    value = re.sub(r"\s+", "", str(v).strip())
    return value[:-2] if value.endswith(".0") else value


def unique_name_lrns(students):
    """Map only unambiguous normalized student names to LRNs."""
    matches = {}
    ambiguous = set()
    for student in students:
        name = norm_name(student.get("name"))
        lrn = student.get("lrn")
        if not name or not lrn:
            continue
        if name in matches and matches[name] != lrn:
            ambiguous.add(name)
        else:
            matches[name] = lrn
    for name in ambiguous:
        matches.pop(name, None)
    return matches


def lrns_in_row(row, known_lrns):
    """Find exact known LRNs anywhere in a grade-sheet row."""
    found = set()
    for value in row:
        lrn = norm_lrn(value)
        if lrn and lrn in known_lrns:
            found.add(lrn)
    return found


def merge_rows(existing, incoming):
    """Keep the first populated cell from either duplicate row."""
    if existing is None:
        return incoming
    merged = []
    for index in range(max(len(existing), len(incoming))):
        old = existing[index] if index < len(existing) else None
        new = incoming[index] if index < len(incoming) else None
        if isinstance(old, str) and (not old.strip() or old.startswith("#")):
            old = None
        if isinstance(new, str) and (not new.strip() or new.startswith("#")):
            new = None
        merged.append(old if old is not None else new)
    return tuple(merged)


def sex_output_folder(value, student_label):
    sex = str(value or "").strip().upper()
    if sex in ("M", "MALE"):
        return "MALE"
    if sex in ("F", "FEMALE"):
        return "FEMALE"
    raise ValueError(f'Hindi matukoy ang sex ni {student_label}: {sex or "walang value"}')


def col_get(row, col):
    i = column_index_from_string(col) - 1
    return row[i] if i < len(row) else None


def find_sheet(wb, name, index):
    for ws in wb.worksheets:
        if ws.title.strip().upper() == name.strip().upper():
            return ws
    if index is not None and index < len(wb.worksheets):
        return wb.worksheets[index]
    raise KeyError(f'Walang sheet na "{name}"')


def safe_filename(s):
    return re.sub(r'[\\/:*?"<>|]', "", s).strip() or "SF10"


def fmt_birthday(v):
    if isinstance(v, (datetime, date)):
        return v.strftime("%m/%d/%Y")
    return v


def check_xlsx(path, label):
    """Linawin kung bakit hindi mabuksan ang file (imbes na teknikal na error)."""
    try:
        with open(path, "rb") as f:
            head = f.read(8)
    except OSError as e:
        raise ValueError(f"Hindi mabuksan ang {label}:\n{os.path.basename(path)}\n{e}")
    name = os.path.basename(path)
    if head[:2] == b"PK":
        try:
            with zipfile.ZipFile(path) as z:
                names = [n.lower() for n in z.namelist()]
        except zipfile.BadZipFile:
            raise ValueError(f"Sira o hindi kumpleto ang {label}:\n{name}\n\nBuksan sa Excel, tapos Save As .xlsx.")
        if "[content_types].xml" in names:
            return
        if any(n.endswith((".xlsx", ".xlsm")) for n in names):
            raise ValueError(f"Ang {label} ay zip archive na may Excel file sa loob:\n{name}\n\nI-extract muna ito, tapos yung Excel file ang piliin.")
        raise ValueError(f"Hindi totoong .xlsx ang {label}:\n{name}\n\nBuksan sa Excel, tapos Save As .xlsx (Excel Workbook), at yun ang piliin.")
    if head.startswith(b"\xd0\xcf\x11\xe0"):
        raise ValueError(f"Ang {label} ay luma (.xls) na format o may password:\n{name}\n\nBuksan sa Excel (alisin ang password kung meron), tapos Save As .xlsx.")
    raise ValueError(f"Hindi Excel file ang {label}:\n{name}")


def list_excel_files(folder, label):
    """Ibalik ang lahat ng Excel workbook sa napiling folder."""
    if not os.path.isdir(folder):
        raise ValueError(f"Hindi makita ang {label} folder:\n{folder}")
    try:
        paths = sorted(
            (
                os.path.join(folder, name)
                for name in os.listdir(folder)
                if name.lower().endswith((".xlsx", ".xlsm"))
                and not name.startswith("~$")
                and os.path.isfile(os.path.join(folder, name))
            ),
            key=str.lower,
        )
    except OSError as e:
        raise ValueError(f"Hindi mabasa ang {label} folder:\n{folder}\n{e}")
    if not paths:
        raise ValueError(f"Walang Excel file sa {label} folder:\n{folder}")
    return paths


def unique_name_lrns(students):
    """I-map ang natatanging pangalan sa LRN; alisin ang mga pangalang hindi ligtas i-match."""
    matches = {}
    ambiguous = set()
    for student in students:
        name, lrn = norm_name(student.get("name")), student.get("lrn")
        if not name or not lrn:
            continue
        if name in matches and matches[name] != lrn:
            ambiguous.add(name)
        else:
            matches[name] = lrn
    for name in ambiguous:
        matches.pop(name, None)
    return matches


def find_template(dirs, name, keywords):
    """Hanapin ang template: eksaktong pangalan muna, tapos kahit bahagyang iba ang pangalan
    (hal. may "Copy of") basta nasa pangalan ang lahat ng keywords. Hindi sensitive sa laki ng letra."""
    for d in dirs:
        if not d or not os.path.isdir(d):
            continue
        p = os.path.join(d, name)
        if os.path.exists(p):
            return p
        for f in sorted(os.listdir(d)):
            up = f.upper()
            if f.startswith("~$") or not up.endswith((".XLSX", ".XLSM")):
                continue
            if all(k in up for k in keywords):
                return os.path.join(d, f)
    return ""


def list_excel_files(folder, label):
    """Return all Excel workbooks in a selected source folder."""
    if not os.path.isdir(folder):
        raise ValueError(f"Hindi makita ang {label} folder:\n{folder}")
    try:
        paths = sorted(
            (
                os.path.join(folder, name)
                for name in os.listdir(folder)
                if name.lower().endswith((".xlsx", ".xlsm"))
                and not name.startswith("~$")
                and os.path.isfile(os.path.join(folder, name))
            ),
            key=str.lower,
        )
    except OSError as exc:
        raise ValueError(f"Hindi mabasa ang {label} folder:\n{folder}\n{exc}") from exc
    if not paths:
        raise ValueError(f"Walang Excel file sa {label} folder:\n{folder}")
    return paths


def list_templates(folder, name, keywords):
    """List matching templates available in the configured template folder."""
    if not os.path.isdir(folder):
        return []
    exact_name = name.upper()
    matches = []
    for filename in sorted(os.listdir(folder), key=str.lower):
        upper_name = filename.upper()
        if filename.startswith("~$") or not upper_name.endswith((".XLSX", ".XLSM")):
            continue
        if upper_name == exact_name or all(keyword.upper() in upper_name for keyword in keywords):
            path = os.path.join(folder, filename)
            if os.path.isfile(path):
                matches.append(path)
    return matches


def list_template_files(folder):
    """List every Excel workbook in a user-selected template folder."""
    if not os.path.isdir(folder):
        raise ValueError(f"Template folder does not exist:\n{folder}")
    try:
        return sorted(
            (
                os.path.join(folder, filename)
                for filename in os.listdir(folder)
                if filename.lower().endswith((".xlsx", ".xlsm"))
                and not filename.startswith("~$")
                and os.path.isfile(os.path.join(folder, filename))
            ),
            key=str.lower,
        )
    except OSError as exc:
        raise ValueError(f"Could not read the template folder:\n{folder}\n{exc}") from exc
