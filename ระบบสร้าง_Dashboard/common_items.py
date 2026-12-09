# -*- coding: utf-8 -*-
"""โมเดลข้อมูลกลาง — ติดตามระดับ "กิจกรรมย่อย" (sub-task)
ลำดับชั้น: แผนหลัก(3) -> กิจกรรม/มาตรการ(48) -> กิจกรรมย่อย(leaf)
leaf = กิจกรรมย่อยของแต่ละกิจกรรม ถ้ากิจกรรมไหนไม่มีย่อย (แผน 3) ใช้ตัวกิจกรรมเองเป็น leaf
"""
import json, os
HERE=os.path.dirname(os.path.abspath(__file__))

# คอลัมน์มาตรฐานสำหรับ SharePoint/CSV (ระดับกิจกรรมย่อย)
CANON=["รหัสกิจกรรม","แผนหลัก","แผนงานย่อย","กิจกรรมหลัก","ชื่อกิจกรรมย่อย","ผู้รับผิดชอบ",
       "เดือน","percent_เป้าหมาย","percent_จริง","สถานะงาน","รายละเอียดการดำเนินการ","ปัญหาอุปสรรค","ผู้รายงาน","วันที่รายงาน"]
DONE,DOING,NOT="เสร็จสิ้น","อยู่ระหว่างดำเนินการ","ยังไม่ดำเนินการ"

def _bits(sched):
    return "".join("1" if i in (sched or []) else "0" for i in range(12))

def build(plan=None):
    """คืน (MONTHS, activities, sections)
       activities[i] = กิจกรรมหลัก 48 ตัว แต่ละตัวมี subs[] (กิจกรรมย่อย)"""
    plan=plan or os.path.join(HERE,"plan_data.json")
    d=json.load(open(plan,encoding="utf-8")); M=d["months"]
    rows=[]
    EXCLUDE_SUBPLANS={"2.5"}   # ตัดแผนงานย่อย 2.5 (BCMS) ออกจาก dashboard
    EXCLUDE_SECTIONS={"1."}    # ตัดแผนหลักที่ 1 ออก แล้วเลื่อนเลขแผน 2->1, 3->2
    d["sections"]=[s for s in d["sections"] if s["code"] not in EXCLUDE_SECTIONS]
    for s in d["sections"]:
        for sub in s["children"]:
            if sub.get("code") in EXCLUDE_SUBPLANS: continue
            if sub["type"]=="measure": rows.append((s["code"],sub,None))
            elif sub["type"]=="subplan":
                if sub["children"]:
                    for m in sub["children"]: rows.append((s["code"],m,sub))
                else: rows.append((s["code"],sub,None))
    # renumber: แผน 2->1, 3->2 (เลขแผน/รหัสกิจกรรมที่แสดงผล; id เดิมคงไว้)
    _rn={"2":"1","3":"2"}
    def _rc(c): return (_rn.get(c.split(".")[0],c.split(".")[0])+c[len(c.split(".")[0]):]) if c else c
    base_w=round(100.0/len(rows),2)
    # weights override
    import csv as _csv; wmap={}
    wp=os.path.join(HERE,"weights.csv")
    if os.path.exists(wp):
        for r in _csv.DictReader(open(wp,encoding="utf-8-sig")):
            try: wmap[r["ID"].strip()]=float(r["weight"])
            except: pass
    acts=[]
    for sc,node,parent in rows:
        subs=[]  # ตัดระดับกิจกรรมย่อยออก — ติดตามที่ระดับกิจกรรม (48 หัวข้อ)
        acts.append({
            "id":node["id"],"section":_rc(sc),
            "subplan":_rc(parent["code"] if parent else node["code"]),
            "code":_rc(node["code"]),"name":node["name"],
            "output":(node.get("indicator") or (parent.get("indicator") if parent else None) or ""),
            "resp":(node.get("resp") or (parent.get("resp") if parent else None) or ""),
            "budget":(node.get("budget") if isinstance(node.get("budget"),(int,float)) else ""),
            "weight":wmap.get(node["id"],base_w),
            "plan":[(v if v is not None else None) for v in (node.get("plan_pct") or [None]*12)],
            "subs":subs,
        })
    sections=[{"code":_rc(s["code"]),"name":(_rc(s["name"].split(" ")[0])+s["name"][len(s["name"].split(" ")[0]):]),"plan":[(v if v is not None else None) for v in (s.get("plan") or [None]*12)]} for s in d["sections"]]
    subplan_names={}
    for sc,node,parent in rows:
        code=_rc(parent["code"] if parent else node["code"])
        nm=parent["name"] if parent else node["name"]
        subplan_names.setdefault(code,nm)
    for _s in sections: _s['name']=_s['name'].replace(' และการบริหารความต่อเนื่องทางธุรกิจ','')
    return M,acts,sections,subplan_names

def leaves(acts):
    """รายการ leaf ที่กรอกผลได้ (กิจกรรมย่อย หรือ กิจกรรมที่ไม่มีย่อย)"""
    out=[]
    for a in acts:
        if a["subs"]:
            for s in a["subs"]:
                out.append({"id":s["id"],"sec":a["section"],"subplan":a["subplan"],
                    "parent_code":a["code"],"parent_name":a["name"],"name":s["name"],"resp":a["resp"]})
        else:
            out.append({"id":a["id"],"sec":a["section"],"subplan":a["subplan"],
                "parent_code":a["code"],"parent_name":a["name"],"name":a["name"],"resp":a["resp"]})
    return out
