import csv
import re
import difflib
from datetime import date, datetime
from io import BytesIO, StringIO
from pathlib import Path
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

FIELDS = ['Effective Date','Provider Last Name','Provider First Name','Group Name','Group ID','NPI','TIN','Speciality','Degree','Address','Zip Code','Phone Number','Fax Number']
REPORT = ['CSV Row','Provider Name','NPI','Status','Total Findings','Affected Columns','Error Details','Recommended Corrections']

def read_csv(raw, required):
    text = raw.decode('utf-8-sig')
    reader = csv.reader(StringIO(text), strict=True)
    headers = [h.strip() for h in next(reader, [])]
    if len(headers) != len(set(headers)):
        raise ValueError('Duplicate column headers are not allowed.')
    missing = [h for h in required if h not in headers]
    if missing:
        raise ValueError('Missing required columns: ' + ', '.join(missing))
    rows, lines = [], []
    while True:
        line = reader.line_num + 1
        try:
            row = next(reader)
        except StopIteration:
            break
        if not row:
            continue
        if len(row) != len(headers):
            raise ValueError(f'CSV row {line} has the wrong number of fields.')
        rows.append([v.strip() for v in row]); lines.append(line)
    return pd.DataFrame(rows, columns=headers, index=lines)

def load_reference(path):
    ref = read_csv(path.read_bytes(), ['Group Name','Group ID'])
    lookup = {}
    for _, row in ref.iterrows():
        key, name = row['Group ID'].upper(), row['Group Name']
        if not key or not name or key in lookup:
            raise ValueError('Reference file contains blank or duplicate group identifiers.')
        lookup[key] = name
    if not lookup:
        raise ValueError('Group reference file is empty.')
    return lookup

def validate(df, lookup):
    findings = []
    duplicates = df['NPI'].ne('') & df['NPI'].duplicated(keep=False)
    names = {name.casefold(): name for name in lookup.values()}
    patterns = {'NPI': (r'[0-9]{10}', '10 numeric digits'), 'TIN': (r'[0-9]{9}', '9 numeric digits'), 'Zip Code': (r'[0-9]{5}(?:-[0-9]{4})?', '5 digits or ZIP+4'), 'Phone Number': (r'(?:[0-9]{10}|[0-9]{3}[-. ][0-9]{3}[-. ][0-9]{4}|\([0-9]{3}\) ?[0-9]{3}[-. ][0-9]{4})', 'a 10-digit US phone number'), 'Fax Number': (r'(?:[0-9]{10}|[0-9]{3}[-. ][0-9]{3}[-. ][0-9]{4}|\([0-9]{3}\) ?[0-9]{3}[-. ][0-9]{4})', 'a 10-digit US fax number')}
    for line, row in df.iterrows():
        issues = []
        def add(field, detail, correction, severity='Error'):
            issues.append((field, detail, correction, severity))
        for field in FIELDS:
            if not row[field]:
                add(field, 'Required value is missing.', 'Enter verified information.')
        for field, (pattern, expected) in patterns.items():
            if row[field] and not re.fullmatch(pattern, row[field]):
                add(field, f'"{row[field]}" must be {expected}.', 'Verify against official provider records.')
        value = row['Effective Date']
        if value:
            parsed = None
            for fmt in ('%m/%d/%Y','%Y-%m-%d'):
                try:
                    parsed = datetime.strptime(value, fmt).date(); break
                except ValueError:
                    pass
            if parsed is None:
                add('Effective Date', f'"{value}" is not a valid date.', 'Use MM/DD/YYYY or YYYY-MM-DD.')
            elif parsed > date.today():
                add('Effective Date', 'Future effective date.', 'Confirm the intended effective date.', 'Review')
        gid, name = row['Group ID'].upper(), row['Group Name']
        official = lookup.get(gid)
        matches = difflib.get_close_matches(name.casefold(), list(names), n=2, cutoff=0.6) if name else []
        suggested = names.get(matches[0]) if len(matches) == 1 or (matches and matches[0] == name.casefold()) else None
        candidate_ids = [k for k,v in lookup.items() if suggested and v.casefold() == suggested.casefold()]
        if gid and official is None:
            add('Group ID', f'"{gid}" is not in the reference file.', f'Possible ID: {candidate_ids[0]}. Verify before applying.' if len(candidate_ids)==1 else 'Verify Group ID against reference records.')
        if name and official and name.casefold() != official.casefold():
            add('Group Name', f'"{name}" does not match the supplied Group ID.', f'Expected name for {gid}: {official}. Verify both fields.')
        elif name and not official and name.casefold() not in names:
            add('Group Name', f'"{name}" is not in the reference file.', f'Possible name: {suggested}. Verify before applying.' if suggested else 'Verify group name against reference records.')
        if duplicates.loc[line]:
            add('NPI', 'NPI appears on multiple roster rows.', 'Review whether multiple affiliations are legitimate.', 'Review')
        if issues:
            findings.append({'CSV Row':line,'Provider Name':(row['Provider First Name']+' '+row['Provider Last Name']).strip() or '(Missing name)','NPI':row['NPI'],'Status':'Error' if any(i[3]=='Error' for i in issues) else 'Review','Total Findings':len(issues),'Affected Columns':', '.join(dict.fromkeys(i[0] for i in issues)),'Error Details':'\n'.join(f'{n}. [{s}] {f}: {d}' for n,(f,d,c,s) in enumerate(issues,1)),'Recommended Corrections':'\n'.join(f'{n}. {f}: {c}' for n,(f,d,c,s) in enumerate(issues,1))})
    return pd.DataFrame(findings, columns=REPORT)

def excel_report(report):
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        report.to_excel(writer, index=False, sheet_name='Validation Findings')
        ws = writer.sheets['Validation Findings']
        ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = PatternFill('solid', fgColor='12334A'); cell.font = Font(color='FFFFFF', bold=True)
        for i,width in enumerate([12,25,16,12,16,36,85,85],1):
            ws.column_dimensions[get_column_letter(i)].width = width
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value,str):
                    cell.data_type = 's'  # Prevent spreadsheet formula execution from uploaded text.
                cell.alignment = Alignment(vertical='top', wrap_text=True)
            ws.row_dimensions[row[0].row].height = min(409, max(35, 32*int(row[4].value)))
    return output.getvalue()

def main():
    import streamlit as st
    st.set_page_config(page_title='ProviderGuard', page_icon='🛡️', layout='wide')
    st.markdown('''<style>
    .stApp {background:#f4f8fa;color:#12334a;}
    .stApp [data-testid="stMarkdownContainer"] p, .stApp label, .stApp h1, .stApp h2, .stApp h3 {color:#12334a;}
    .hero {background:#12334a;padding:30px;border-radius:14px;margin-bottom:24px;color:white;}
    .hero h1 {color:white !important;margin:0;}.hero p {color:#bdeee8 !important;}
    [data-testid="stMetric"] {background:white;border:1px solid #dce8eb;border-radius:12px;padding:18px; color:#12334a;}
    [data-testid="stMetricValue"] {color:#087f80;}
    </style><div class="hero"><h1>ProviderGuard</h1><p>Healthcare Provider Data Validation System</p></div>''', unsafe_allow_html=True)
    st.caption('Capstone prototype • Use fictional or authorized test data only. Do not upload confidential records to a public deployment.')
    # Downloadable demonstration files
    st.subheader("Download sample provider rosters")
    st.write("Use these fictional sample files to test ProviderGuard's validation capabilities.")

    sample_files = [
        ("Clean Provider Roster", "10 passing records", "provider_data.csv"),
        ("Provider Roster With Errors", "10 flagged records and 20 findings", "provider_data_wrong.csv"),
        ("Duplicate NPI Roster", "3 records requiring manual review", "provider_data_dupeNPI.csv"),
        ("Missing Column Roster", "Demonstrates missing NPI column detection", "provider_data_missingColumn.csv"),
    ]

    sample_columns = st.columns(2)

    for i, (label, description, filename) in enumerate(sample_files):
        with sample_columns[i % 2]:
            st.markdown(f"**{label}**")
            st.caption(description)

            sample_path = Path(__file__).resolve().parent / filename

            if sample_path.exists():
                st.download_button(
                    label="Download CSV",
                    data=sample_path.read_bytes(),
                    file_name=filename,
                    mime="text/csv",
                    key=f"sample_{i}"
                )
            else:
                st.warning("Sample file unavailable.")

    st.divider()
    st.subheader('Upload provider roster')
    st.write('Upload a CSV containing the required provider fields. The tool checks data completeness, formats and group reference consistency.')
    with st.expander('Required CSV columns and validation scope'):
        st.write(', '.join(FIELDS))
        st.write('All 13 fields are required for this prototype. NPI, TIN, ZIP, phone and fax checks are format-only; names and addresses are checked for completeness, not verified externally. Duplicate NPIs and future dates require review.')
    uploaded = st.file_uploader('Select provider CSV', type=['csv'])
    if uploaded is None:
        return
    try:
        df = read_csv(uploaded.getvalue(), FIELDS)
        lookup = load_reference(Path(__file__).resolve().parent / 'group_reference.csv')
        if df.empty:
            st.warning('The CSV contains no provider records.'); return
        report = validate(df, lookup)
    except (ValueError, OSError, UnicodeError, csv.Error) as exc:
        st.error(f'Unable to validate file: {exc}'); return
    st.subheader('Validation summary')
    cols = st.columns(4)
    for col,label,value in zip(cols,['Records reviewed','Passed','Flagged records','Total findings'],[len(df),len(df)-len(report),len(report),int(report['Total Findings'].sum())]):
        col.metric(label,value)
    if report.empty:
        st.success('All records passed the configured validation checks.')
    else:
        if report['Status'].eq('Error').any():
            st.error('Error detected in file, please download error report for details.')
        else:
            st.warning('Records require manual review. Please download the report for details.')
        st.dataframe(report, hide_index=True, use_container_width=True)
        st.download_button('Download Excel Error Report', data=excel_report(report), file_name='ProviderGuard_Error_Report.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    with st.expander('View uploaded provider data'):
        st.dataframe(df, use_container_width=True)
    st.caption('ProviderGuard | Healthcare Data Integrity & Validation')

if __name__ == '__main__':
    main()
    
