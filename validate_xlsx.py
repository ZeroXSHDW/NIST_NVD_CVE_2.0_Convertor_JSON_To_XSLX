"""
NIST CVE Data Integrity Validator
----------------------------------
Verifies the generated XLSX workbook against the source JSON files to
ensure 100% data accuracy and consistency.
"""

import json
import re
from pathlib import Path
from openpyxl import load_workbook

# --- Configuration ---
DATA_DIR = Path(__file__).parent / "nvd_data"
XLSX_PATH = Path(__file__).parent / 'NIST_CVE_Compiled.xlsx'

# Columns order used in the workbook
COLUMNS = ['cve_id', 'description', 'published', 'lastModified', 'baseScore', 'severity', 'vectorString']

def clean_text(text):
    if not isinstance(text, str):
        return str(text or '')
    # Normalize variants of line endings: \r\n, \n\r, \r to \n
    return text.replace('\r\n', '\n').replace('\n\r', '\n').replace('\r', '\n')


def normalize(val):
    if val is None or val == "":
        return ""
    # Normalize float scores for consistent comparison
    try:
        f = float(val)
        # Preserve integer representation: if val was an int or a string
        # without a decimal point, keep it from becoming "X.0"
        if isinstance(val, int):
            return str(val)
        if isinstance(val, float):
            return str(f)
        if isinstance(val, str):
            # If the string represents an integer (no decimal point),
            # keep the original form to avoid "5.0" vs "5"
            try:
                int(val)
                return val
            except ValueError:
                pass
            # For non-integer strings, normalize to float representation
            return str(f)
        return str(f)
    except (TypeError, ValueError):
        # Normalize line endings
        return clean_text(val)


def extract_entry(cve_entry):
    cve_id = str(cve_entry.get('id') or '')
    description = ''
    descriptions = cve_entry.get('descriptions')
    if isinstance(descriptions, list):
        for desc in descriptions:
            if isinstance(desc, dict) and desc.get('lang') == 'en':
                description = clean_text(desc.get('value', ''))
                break
    published = str(cve_entry.get('published') or '')
    last_modified = str(cve_entry.get('lastModified') or '')

    base_score = ''
    severity = ''
    vector = ''
    metrics = cve_entry.get('metrics')
    if not isinstance(metrics, dict):
        metrics = {}

    # Ordered list of standards to check
    metric_keys = ['cvssMetricV40', 'cvssMetricV31', 'cvssMetricV30', 'cvssMetricV2']

    found_metric = None
    # First priority: Primary metric
    for key in metric_keys:
        for m in metrics.get(key) or []:
            if isinstance(m, dict) and m.get('type') == 'Primary':
                found_metric = (key, m)
                break
        if found_metric:
            break

    # Second priority: Any metric (Secondary/etc.)
    # Prefer metrics that have valid cvssData dict; fall back to any dict metric
    if not found_metric:
        # First pass: look for metrics with valid cvssData
        for key in metric_keys:
            for m in metrics.get(key) or []:
                if isinstance(m, dict) and isinstance(m.get('cvssData'), dict):
                    found_metric = (key, m)
                    break
            if found_metric:
                break
        # Second pass: fall back to any dict metric if no metric has valid cvssData
        if not found_metric:
            # Iterate all metrics and prefer those with baseSeverity/severity fields
            best_metric = None
            best_key = None
            for key in metric_keys:
                for m in metrics.get(key) or []:
                    if isinstance(m, dict):
                        # Prefer metrics that have baseSeverity or severity
                        has_severity = bool(m.get('baseSeverity') or m.get('severity'))
                        if best_metric is None:
                            best_metric = (key, m)
                            best_key = key
                        elif has_severity and not (
                            best_metric[1].get('baseSeverity') or best_metric[1].get('severity')
                        ):
                            best_metric = (key, m)
                            best_key = key
                        elif not (
                            best_metric[1].get('baseSeverity') or best_metric[1].get('severity')
                        ) and not has_severity:
                            # Keep the first found if neither has severity fields
                            pass
            if best_metric:
                found_metric = best_metric

    if found_metric:
        key, m = found_metric
        cvss_data = m.get('cvssData')
        if isinstance(cvss_data, dict):
            ds = cvss_data.get('baseScore')
            base_score = normalize(ds) if ds is not None else ''
            severity = cvss_data.get('baseSeverity') or m.get('baseSeverity') or m.get('severity') or ''
            vector = cvss_data.get('vectorString') or ''
        else:
            # cvss_data is None or not a dict; fall back to metric-level fields
            base_score = ''
            severity = m.get('baseSeverity') or m.get('severity') or ''
            vector = ''

    # Normalize baseScore to string for consistent comparison
    base_score = normalize(base_score) if base_score else ''

    return {
        'cve_id': cve_id,
        'description': description,
        'published': published,
        'lastModified': last_modified,
        'baseScore': base_score,
        'severity': severity if severity is not None else '',
        'vectorString': vector if vector is not None else '',
    }

def normalize(val):
    if val is None or val == "":
        return ""
    # Normalize float scores for consistent comparison
    try:
        f = float(val)
        # Preserve integer representation: if val was an int or a string
        # without a decimal point, keep it from becoming "X.0"
        if isinstance(val, int):
            return str(val)
        if isinstance(val, float):
            return str(f)
        if isinstance(val, str):
            # If the string represents an integer (no decimal point),
            # keep the original form to avoid "5.0" vs "5"
            try:
                int(val)
                return val
            except ValueError:
                pass
            # For non-integer strings, normalize to float representation
            return str(f)
        return str(f)
    except (TypeError, ValueError):
        # Normalize line endings
        return clean_text(val)

def main():
    print(f"Loading workbook {XLSX_PATH} for definitive perfection check...")
    wb = load_workbook(XLSX_PATH, read_only=True)
    mismatches = []
    json_files = sorted(DATA_DIR.glob('nvdcve-2.0-*.json'))
    for json_path in json_files:
        year_match = re.search(r'nvdcve-2\.0-(\d{4})\.json', json_path.name)
        if not year_match:
            continue
        year = year_match.group(1)
        ws = wb[year]
        print(f"Checking {year}...")
        with open(json_path, 'r', encoding='utf-8') as f:
            json_data = json.load(f)
        vulns = json_data.get('vulnerabilities', [])
        # Build lookup
        json_lookup = {v['cve']['id']: extract_entry(v['cve']) for v in vulns}
        # Iterate rows
        for row in ws.iter_rows(min_row=2, values_only=True):
            row_dict = dict(zip(COLUMNS, row))
            cve_id = row_dict['cve_id']
            if cve_id not in json_lookup:
                mismatches.append((year, cve_id, 'Missing in JSON'))
                continue
            json_entry = json_lookup[cve_id]
            for key in COLUMNS:
                wb_val = normalize(row_dict[key])
                js_val = normalize(json_entry[key])
                if wb_val != js_val:
                    mismatches.append((year, cve_id, key, wb_val, js_val))
    if mismatches:
        print('Found mismatches:')
        for m in mismatches[:10]:
            print(m)
        print(f"Total mismatches: {len(mismatches)}")
        return 1
    print('All rows match source JSON perfectly.')
    return 0

if __name__ == '__main__':
    import sys
    sys.exit(main() or 0)
