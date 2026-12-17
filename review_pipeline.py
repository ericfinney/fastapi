"""Immutable source snapshots, text-only review, and workbook value validation."""
from copy import deepcopy
from decimal import Decimal, ROUND_HALF_UP
from openpyxl import load_workbook
from copy_ready import round_dollar
import re

def prepare_snapshot(data):
    result=deepcopy(data)
    for i,row in enumerate(result.get("sign_types",[]),1):
        row["row_id"]=f"r{i:04d}"
    for i,row in enumerate(result.get("exclusions",[]),1):
        row["exclusion_id"]=f"x{i:04d}"
    return result

def review_page(data, start=0, limit=20):
    if start<0 or limit<1 or limit>30: raise ValueError("Use start >= 0 and limit 1–30.")
    rows=[r for r in data["sign_types"] if r.get("qty") is not None and r.get("unit_price") is not None]
    batch=rows[start:start+limit]
    # Pricing is visible for context, but not accepted as update input.
    items=[{k:r.get(k) for k in ("row_id","package","page","code","description","summary","role","qty","unit_price","extended_total","fabrication_notes")} for r in batch]
    for r in items:
        if r.get("fabrication_notes"): r["fabrication_notes"]=r["fabrication_notes"][:3500]
    exclusion_items=data.get("exclusions",[])[start:start+limit]
    return {"start":start,"next_start":start+limit if start+limit<max(len(rows),len(data.get("exclusions",[]))) else None,
            "priced_sign_rows":len(rows),"items":items,"exclusions":exclusion_items}

def apply_review(snapshot, descriptions, confirmed_exclusion_ids):
    data=deepcopy(snapshot)
    rows={r["row_id"]:r for r in data["sign_types"] if r.get("qty") is not None and r.get("unit_price") is not None}
    used=set()
    for edit in descriptions:
        rid=edit["row_id"]; description=edit["description"].strip()
        if rid not in rows or rid in used: raise ValueError("Unknown or repeated row ID.")
        if not description or len(description)>1600:
            raise ValueError("Description must contain 1–1600 characters.")
        if rows[rid].get("role")=="review":
            raise ValueError("Ambiguous price option cannot be promoted by a description edit.")
        used.add(rid)
        rows[rid]["summary"]=description
        rows[rid]["reviewed_description"]=description
    known={r["exclusion_id"]:r for r in data.get("exclusions",[])}
    if len(set(confirmed_exclusion_ids))!=len(confirmed_exclusion_ids) or any(id not in known for id in confirmed_exclusion_ids):
        raise ValueError("Unknown or duplicate exclusion ID.")
    # Only append exclusions explicitly identified by source parser; no inferred
    # exclusions and no changes to priced rows. Keep exclusions outside price totals.
    for id in confirmed_exclusion_ids:
        x=known[id]
        if x.get("priced_conflict"):
            raise ValueError(f"{id}: source contains a conflicting priced sign; review manually.")
        new_row={"sign_type":x["source_header"],"code":x["code"],
            "summary":x["description"]+" — "+x["source_note"],"qty":None,"unit_price":None,
            "extended_total":None,"role":"exclusion","package":x["package"],
            "page":x["page"],"exclusion_id":id}
        # Keep the exclusion inside the identified source package, close to
        # its source page, without splitting a base/alternate sequence.
        target=[i for i,r in enumerate(data["sign_types"]) if r.get("package","Ungrouped")==x["package"]]
        prior=[i for i in target if data["sign_types"][i].get("page",0)<=x["page"]]
        at=(prior[-1]+1 if prior else target[0]+1 if target else len(data["sign_types"]))
        while at<len(data["sign_types"]) and data["sign_types"][at].get("role")=="alternate":
            at+=1
        data["sign_types"].insert(at,new_row)
    return data

def validate_workbook(path, data):
    book=load_workbook(path,read_only=False,data_only=False)
    ws=book["Copy into job"]
    expected=[r for r in data["sign_types"] if r.get("role")!="review"]
    errors=[]
    if ws.max_row!=len(expected)+1: errors.append("Unexpected paste row count.")
    rounded_total=Decimal(0); base_count=0; alternate_count=0
    for index,row in enumerate(expected,2):
        b,c,d,e,f=[ws.cell(index,i) for i in range(2,7)]
        qty,unit=row.get("qty"),row.get("unit_price")
        role=row.get("role")
        if qty is None or unit is None:
            if d.value is not None or e.value is not None or f.value is not None:
                errors.append(f"Row {index}: non-priced row has a price or quantity.")
            if role=="exclusion" and (b.value!=row.get("code") or c.value!=row.get("summary")):
                errors.append(f"Row {index}: excluded sign code or description missing.")
        elif role=="alternate":
            alternate_count+=1
            if b.value is not None or d.value is not None or f.value is not None or e.value!=round_dollar(unit):
                errors.append(f"Row {index}: alternate financial cells differ from source rules.")
        else:
            base_count+=1
            if d.value!=qty or e.value!=round_dollar(unit) or f.value!=f"=D{index}*E{index}":
                errors.append(f"Row {index}: quantity, price or extension formula mismatch.")
            if "code" in row and b.value!=row["code"] and not (b.value is None and not row["code"]):
                errors.append(f"Row {index}: sign code differs from source.")
            rounded_total+=Decimal(str(qty))*round_dollar(unit)
        if row.get("reviewed_description"):
            expected_desc=("Alternate: " if role=="alternate" else "")+row["reviewed_description"]
            if c.value!=expected_desc: errors.append(f"Row {index}: reviewed description differs.")
        if any(cell.protection.locked for cell in [b,c,d,e]) or not f.protection.locked:
            errors.append(f"Row {index}: protection flags incorrect.")
        if c.data_type=="f" or b.data_type=="f": errors.append(f"Row {index}: formula in text field.")
    if not ws.protection.sheet: errors.append("Paste sheet is not protected.")
    review=book["Review and paste"]
    values={r[0].value:r[1].value for r in review.iter_rows(min_col=1,max_col=2)}
    for label in ("Sales tax","Escalation"):
        if label not in values or values[label] is not None: errors.append(f"{label} must be present and blank.")
    if values.get("Rounded sign subtotal")!=float(rounded_total): errors.append("Displayed subtotal mismatch.")
    for category,label in [("shipping","Shipping & Crating"),("installation","Installation"),("permitting","Permitting (review placement)")]:
        expected_charge=None if data.get(category+"_tbd") else round_dollar(sum((Decimal(str(r.get("extended_total") or 0)) for r in data.get(category,[])),Decimal(0)))
        if values.get(label)!=expected_charge: errors.append(f"{label} differs from source.")
    book.close()
    return {"passed":not errors,"errors":errors,"base_rows":base_count,"alternate_rows":alternate_count,"rounded_sign_subtotal":float(rounded_total),"excluded_rows":sum(r.get("role")=="exclusion" for r in expected)}
