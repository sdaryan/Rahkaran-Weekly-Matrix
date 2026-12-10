"""Build a source distribution from a positive list (never collect workbooks by glob)."""
import argparse
import hashlib
from pathlib import Path
import re
from zipfile import ZIP_DEFLATED, ZipFile

ROOT = Path(__file__).resolve().parents[1]
FILES = '''README.md requirements.txt .gitignore .github/workflows/test.yml
weekly_matrix.py matrix_layout.py matrix_pivots.py pivot_layout.py run_weekly.bat
examples/make_demo.py tests/test_report.py docs/images/workflow.svg docs/RELEASE.md
tools/package.py template/weekly_template.xlsx template/Production_Pivot_Template.xlsx
export/Export_Format.xlsx export/PivotExport.bas export/WorkbookEvents.vba export/button.xml export/vbaProject.bin'''.split()

if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('version', help='vMAJOR.MINOR.PATCH or vMAJOR.MINOR.PATCH-rc.N')
    version = parser.parse_args().version
    if not re.fullmatch(r'v\d+\.\d+\.\d+(?:-rc\.\d+)?', version):
        parser.error('Invalid version tag')
    name = 'weekly-matrix-' + version
    out = ROOT/'dist'/(name + '.zip')
    out.parent.mkdir(exist_ok=True)
    with ZipFile(out, 'w', ZIP_DEFLATED) as archive:
        for f in FILES + (['LICENSE'] if (ROOT/'LICENSE').is_file() else []):
            archive.write(ROOT/f, name+'/'+f)
    digest = hashlib.sha256(out.read_bytes()).hexdigest()
    out.with_suffix('.zip.sha256').write_text(f'{digest}  {out.name}\n', encoding='ascii')
    print(out, digest)
