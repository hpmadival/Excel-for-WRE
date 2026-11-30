"""Checks every workbook: recalculates it, then fills each yellow answer cell with the right answer
and confirms that every self-check says 'Correct'."""
import glob, json, os, re, shutil, subprocess, sys
from openpyxl import load_workbook

RECALC = glob.glob("/root/.claude/skills/synced/*/xlsx/scripts/recalc.py")[0]
OUT = os.path.join(os.path.dirname(__file__), "..", "..", "workbooks")


def recalc(path):
    r = subprocess.run([sys.executable, RECALC, path, "300"], capture_output=True, text=True)
    return json.loads(r.stdout)


def main(files):
    ok_all = True
    for f in files:
        res = recalc(f)
        msg = f"{os.path.basename(f)}: {res.get('status')} formulas={res.get('total_formulas')} errors={res.get('total_errors')}"
        if res.get("not_computed"):
            msg += f" not computed={res['not_computed']}"
        # self-check test on a copy
        tmp = "/tmp/verify-" + os.path.basename(f)
        shutil.copy(f, tmp)
        wb = load_workbook(tmp)
        checks = []
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    v = c.value
                    if isinstance(v, str) and v.startswith('=IF(') and '"Correct","Try again"' in v:
                        m = re.match(r'=IF\((\w+)="","",IF\(ABS\(\w+-\((.*)\)\)<=', v)
                        ws[m.group(1)] = "=" + m.group(2)
                        checks.append((ws.title, c.coordinate))
        wb.save(tmp)
        r2 = recalc(tmp)
        wbv = load_workbook(tmp, data_only=True)
        bad = [(s, c, wbv[s][c].value) for s, c in checks if wbv[s][c].value != "Correct"]
        msg += f" | self-checks {len(checks) - len(bad)}/{len(checks)} correct"
        if bad or res.get("status") != "success":
            ok_all = False
            msg += f"  PROBLEMS: {bad}"
        print(msg)
    return ok_all


if __name__ == "__main__":
    files = sys.argv[1:] or sorted(glob.glob(os.path.join(OUT, "*.xlsx")))
    sys.exit(0 if main(files) else 1)
