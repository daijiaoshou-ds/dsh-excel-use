# -*- coding: utf-8 -*-
"""
只读扫描：在 7 份底稿中定位 TB 审定报表各科目金额出现的位置。
不修改任何文件。写结果到 stdout(JSON)。
"""
import os, sys, json
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

TARGETS = {
    "短期借款":   15011000.00,
    "应付票据":   36371905.80,
    "应付账款":   91712408.15,
    "预收款项":   1065702.05,
    "应交税费":   2684989.43,
    "其他应付款": 1775554.46,
    "管理费用":   42369902.36,
}
FILES = ["短期借款.xlsx", "应付票据.xlsx", "应付账款.xlsx", "预收账款.xlsx",
         "应交税费.xlsx", "其他应付款.xlsx", "管理费用.xlsx"]
TOL = 0.005

def txt(v):
    if v is None: return ""
    return str(v).strip()

def main():
    hits_num, hits_lbl, errs = [], [], []
    for fn in FILES:
        path = os.path.join(BASE, fn)
        try:
            wb = load_workbook(path, data_only=True)
        except Exception as e:
            errs.append(dict(file=fn, error="OWL_LOAD_FAIL: " + repr(e).splitlines()[-1][:160]))
            continue
        for ws in wb.worksheets:
            try:
                for row in ws.iter_rows():
                    for c in row:
                        v = c.value
                        if isinstance(v, (int, float)) and not isinstance(v, bool):
                            for name, tgt in TARGETS.items():
                                if abs(float(v) - tgt) <= TOL:
                                    hits_num.append(dict(file=fn, sheet=ws.title,
                                        state=ws.sheet_state, cell=c.coordinate,
                                        value=round(float(v), 2), target=name))
                        elif isinstance(v, str) and "审定" in v and len(v) < 40:
                            hits_lbl.append(dict(file=fn, sheet=ws.title,
                                 state=ws.sheet_state, cell=c.coordinate,
                                 text=v.strip()))
            except Exception as e:
                errs.append(dict(file=fn, sheet=ws.title, error=repr(e)[:200]))
        wb.close()
    with open(os.path.join(BASE, "_work", "01_locate.json"), "w", encoding="utf-8") as f:
        json.dump(dict(num=hits_num, lbl=hits_lbl, err=errs), f, ensure_ascii=False, indent=1)
    print("ok", len(hits_num), len(hits_lbl), len(errs))

if __name__ == "__main__":
    main()
