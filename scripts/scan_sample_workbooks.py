"""Full Wind-formula extraction from every sample workbook.
Writes to reference/xla/sample_formulas.txt, appending per file."""
import sys, os, time
sys.stdout.reconfigure(encoding='utf-8', line_buffering=True)
import xlwings as xw

OUT = r'C:\Users\znsun\Projects\Wind Excel MCP\wind-excel-mcp\reference\xla\sample_formulas.txt'
FUNCS = r'C:\Users\znsun\Projects\Wind Excel MCP\Functions'
SAMPLES = ['WindEvaluator2.xls', 'WindEvaluator2_EN.xls', 'PE-Band.xls',
           'PE-Band_EN.xls', 'BondFutures.xlsm', 'HKQ.xls']


def scan_workbook(app, src, fout):
    fout.write(f'\n========== {os.path.basename(src)} ==========\n')
    fout.flush()
    print(f'[{os.path.basename(src)}]', flush=True)
    try:
        wb = app.books.open(src, read_only=True, update_links=False,
                            ignore_read_only_recommended=True)
    except Exception as e:
        fout.write(f'  OPEN ERR: {e}\n'); fout.flush()
        print(f'  OPEN ERR: {e}', flush=True)
        return
    try:
        for sht in list(wb.sheets):
            try:
                ur = sht.used_range
                rows, cols = ur.shape
            except Exception as e:
                fout.write(f'  Sheet "{sht.name}" — ur err: {e}\n'); fout.flush()
                continue
            if rows == 0:
                continue
            fout.write(f'\n--- Sheet "{sht.name}" {rows}x{cols} ---\n')
            count = 0
            # Use raw block read instead of cell-by-cell for speed
            try:
                # Read formulas array
                formulas = ur.formula
            except Exception:
                formulas = None
            # win32com marshals a multi-cell range as a TUPLE of tuples
            # (never lists) — a list-only check made every multi-cell sheet
            # report 0 formulas while the script still exited 0.
            if isinstance(formulas, (list, tuple)):
                for r in range(len(formulas)):
                    row = formulas[r] if isinstance(formulas[r], (list, tuple)) else [formulas[r]]
                    for c, f in enumerate(row):
                        if isinstance(f, str) and f.startswith('='):
                            addr = xw.utils.col_name(c + ur.column) + str(r + ur.row)
                            fout.write(f'  [{sht.name}!{addr}] {f[:400]}\n')
                            count += 1
            elif isinstance(formulas, str) and formulas.startswith('='):
                count += 1
                fout.write(f'  [{sht.name}!single] {formulas[:400]}\n')
            fout.write(f'  ({sht.name}: {count} formulas)\n')
            fout.flush()
            print(f'  {sht.name}: {count}', flush=True)
    finally:
        try: wb.close()
        except: pass


def main():
    app = xw.App(visible=False, add_book=False)
    app.api.DisplayAlerts = False
    app.api.AskToUpdateLinks = False
    time.sleep(2)
    with open(OUT, 'a', encoding='utf-8', buffering=1) as fout:
        fout.write('\n\n##### FULL SCAN RESTART ' + time.strftime('%Y-%m-%d %H:%M') + ' #####\n')
        for fn in SAMPLES:
            src = os.path.join(FUNCS, fn)
            if not os.path.exists(src):
                print(f'SKIP: {fn} not found', flush=True); continue
            scan_workbook(app, src, fout)
    try: app.quit()
    except: pass
    print('DONE', flush=True)


if __name__ == '__main__':
    main()
