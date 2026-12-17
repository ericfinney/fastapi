"""Copy-ready workbook; destination job workbook remains untouched."""
from decimal import Decimal, ROUND_HALF_UP
from copy import copy
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Protection, Alignment
from openpyxl.utils import get_column_letter

def money(value):
    return Decimal(str(value or 0))

def round_dollar(value):
    return int(money(value).quantize(Decimal("1"), rounding=ROUND_HALF_UP))

def text_cell(cell, value):
    # Treat source strings as literal data, never as Excel formulas.
    cell.value = str(value or "")
    cell.data_type = "s"

def make_copy_workbook(data, output_path, template_path, split_sign_type, document_type="auto"):
    if document_type == "auto":
        document_type = "budgetary" if data.get("budgetary") else "proposal"
    target = {"budgetary": ("crmEstimate", 29), "proposal": ("New CRM Proposal", 28)}
    if document_type not in target:
        raise ValueError("Choose budgetary or proposal; change orders require separate contract values.")
    sheet_name, dest_row = target[document_type]
    all_rows = data.get("sign_types") or []
    priced = [i for i in all_rows if i.get("qty") is not None and i.get("unit_price") is not None]
    held = [r for r in priced if r.get("role")=="review"]
    alternates = [r for r in priced if r.get("role")=="alternate"]
    rows = [r for r in all_rows if r.get("role")!="review"]
    if not priced:
        raise ValueError("No priced sign rows found.")
    book = Workbook()
    ws = book.active
    ws.title = "Copy into job"
    source = load_workbook(template_path)
    style = source["Proposal"]
    for col in "BCDE":
        ws.column_dimensions[col].width = style.column_dimensions[col].width
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["F"].width = 15
    for i, label in enumerate(("Item", "Sign Type", "Description", "Qty", "Unit Price", "Total"), 1):
        c = ws.cell(1, i, label)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="23435C")
        c.alignment = Alignment(wrap_text=True)
    warnings = []
    if held:
        warnings.append(f"{len(held)} potential alternate/option rows are excluded from the draft paste range. Review Source audit and resolve all selections before pasting.")
    if held:
        warnings.append("Some option labels or quantities do not match the preceding base type. Confirm manually.")
    raw_sign_total = Decimal(0)
    rounded_total = Decimal(0)
    previous_code = None
    consecutive_alts=0
    for r, row in enumerate(rows, 2):
        raw = row.get("sign_type", "")
        code, description = (row["code"],row.get("summary","")) if "code" in row else split_sign_type(raw)
        qty, unit = row.get("qty"), row.get("unit_price")
        for c in range(1,7):
            source_cell = style.cell(28,c)
            dest = ws.cell(r,c)
            dest.font = copy(source_cell.font)
            dest.border = copy(source_cell.border)
            dest.alignment = copy(source_cell.alignment)
            dest.number_format = source_cell.number_format
            dest.protection = Protection(locked=c not in (2,3,4,5))
        ws.cell(r,1,r-1)
        if qty is None or unit is None:
            if row.get("role")=="exclusion":
                text_cell(ws.cell(r,2),row.get("code",""))
                text_cell(ws.cell(r,3),row.get("summary",raw))
            else:
                text_cell(ws.cell(r,3),raw)
            previous_code = None
            continue
        if row.get("role")=="alternate":
            consecutive_alts+=1
            text_cell(ws.cell(r,3),"Alternate: "+(description or raw))
            ws.cell(r,5,round_dollar(unit))
            ws.cell(r,5).number_format='"$"#,##0'
            if consecutive_alts>1:
                warnings.append(f"Multiple alternatives for {code}; verify destination VE formulas and select only the intended option.")
            continue
        consecutive_alts=0
        # Duplicate types can be separate scopes; don't silently discard.
        if code and previous_code == code:
            warnings.append(f"Repeated sign type {code}; confirm whether separate item or alternate.")
        previous_code = code
        text_cell(ws.cell(r,2),code)
        text_cell(ws.cell(r,3),description or raw)
        ws.cell(r,4,qty)
        ws.cell(r,5,round_dollar(unit))
        ws.cell(r,6,f"=D{r}*E{r}")
        ws.cell(r,5).number_format = '"$"#,##0'
        ws.cell(r,6).number_format = '"$"#,##0.00'
        raw_sign_total += money(row.get("extended_total"))
        rounded_total += money(qty)*round_dollar(unit)
        if abs(money(qty)*money(unit)-money(row.get("extended_total"))) > Decimal("0.02"):
            warnings.append(f"{code or raw}: source quantity × unit price differs from printed extended total.")
    source.close()
    ws.freeze_panes = "B2"
    ws.protection.sheet = True
    ws.protection.selectLockedCells = True
    ws.protection.selectUnlockedCells = False
    ws.print_options.horizontalCentered = True
    ws.print_area = f"A1:F{len(rows)+1}"
    # All service charges are deliberately outside copy selection. No tax or escalation values.
    services = {k:sum((money(x.get("extended_total")) for x in data.get(k,[])), Decimal(0)) for k in ("shipping","installation","permitting")}
    for category in ("installation","permitting"):
        if data.get(category+"_tbd"):
            warnings.append(f"{category.title()} is explicitly TBD in source; leave blank and do not treat as zero.")
    source_total = data.get("totals",{}).get("total")
    all_sign_total = sum((money(r.get("extended_total")) for r in priced),Decimal(0))
    parsed_total = all_sign_total + sum(services.values())
    if source_total is None:
        warnings.append("Printed estimate grand total not detected; verify source.")
    elif abs(parsed_total-money(source_total)) > Decimal("0.01"):
        warnings.append(f"Printed priced lines total {parsed_total:,.2f}; PDF grand total {money(source_total):,.2f}; difference {parsed_total-money(source_total):,.2f}.")
    # Destination template contains protected special rows immediately after 24 body rows.
    if len(rows) > 24:
        warnings.append("More than 24 rows. Expand the editable body in the job workbook using your normal authorized workflow before pasting; don't overwrite the footer.")
    summary = book.create_sheet("Review and paste")
    summary.column_dimensions["A"].width = 38
    summary.column_dimensions["B"].width = 100
    entries = [
        ("Destination sheet",sheet_name),
        ("Copy only (after review)",f"'Copy into job'!B2:E{len(rows)+1}"),
        ("Paste values starting at",f"{sheet_name}!B{dest_row}"),
        ("Important",("DO NOT PASTE until held alternatives are resolved. " if held else "")+"Use Paste Special > Values; leave locked formulas, CRM data, tax and escalation untouched."),
        ("Capacity","Verify destination rows B:E are editable, contiguous and sufficient before pasting."),
        ("Source job ID",data.get("project_id")),("Source project",data.get("project_description")),
        ("Source customer",data.get("sold_to",{}).get("name")),
        ("Source date",data.get("estimate_date")),
        ("Priced sign items",len(priced)),
        ("Rounded sign subtotal",float(rounded_total)),("Source printed base sign total",float(raw_sign_total)),("Source all sign options total",float(all_sign_total)),("Held options",len(held)),("Alternate rows included",len(alternates)),
        ("Shipping & Crating",round_dollar(services["shipping"])),
        ("Installation",None if data.get("installation_tbd") else round_dollar(services["installation"])),
        ("Permitting (review placement)",None if data.get("permitting_tbd") else round_dollar(services["permitting"])),
        ("Sales tax",None),("Escalation",None),
        ("Draft known charges before tax, escalation and TBD",float(rounded_total + sum(round_dollar(v) for v in services.values()))),("All source priced rows total",float(parsed_total)),
        ("Source PDF grand total",source_total),
        ("Status","Review required" if warnings else "Ready for internal review"),
    ]
    for k,v in entries:
        summary.append([k,None])
        c=summary.cell(summary.max_row,2)
        if isinstance(v,str): text_cell(c,v)
        else: c.value=v
        summary.cell(summary.max_row,1).font=Font(bold=True)
        c.alignment=Alignment(wrap_text=True)
    for warning in warnings:
        summary.append(["Review warning",None])
        text_cell(summary.cell(summary.max_row,2),warning)
        summary.cell(summary.max_row,2).alignment=Alignment(wrap_text=True)
        summary.row_dimensions[summary.max_row].height=30
    summary.row_dimensions[4].height=45
    if data.get("priced_rows"):
        audit=book.create_sheet("Source audit")
        audit.append(["Package","PDF Page","Category","Role","Sign type","Source description","Qty","Raw Unit Price","Source Extended","Rounded Unit Price","Rounded Extension","Fabrication notes (source)"])
        for n,r in enumerate(data["priced_rows"],2):
            for c,v in enumerate([r.get("package"),r.get("page"),r.get("category"),r.get("role","service"),r.get("code"),r.get("description"),r.get("qty"),r.get("unit_price"),r.get("extended_total"),round_dollar(r.get("unit_price")),money(r.get("qty"))*round_dollar(r.get("unit_price")),r.get("fabrication_notes")],1):
                if isinstance(v,str): text_cell(audit.cell(n,c),v)
                else: audit.cell(n,c).value=float(v) if isinstance(v,Decimal) else v
            if r.get("role") in ("alternate","review"):
                for c in audit[n]: c.fill=PatternFill("solid",fgColor="FFF1C2")
        for i,w in enumerate([23,11,17,15,16,74,10,19,19,19,19,100],1):
            audit.column_dimensions[get_column_letter(i)].width=w
        audit.freeze_panes="G2";audit.auto_filter.ref=audit.dimensions
        for c in audit[1]: c.font=Font(bold=True,color="FFFFFF");c.fill=PatternFill("solid",fgColor="23435C")
        for r in audit.iter_rows(min_row=2,min_col=8,max_col=11):
            for c in r: c.number_format='"$"#,##0.00##'
        packages=book.create_sheet("Package totals")
        packages.append(["Package","Base sign (source)","Held options (source)","Shipping","Installation","Permitting","All source lines"])
        for group in dict.fromkeys(r.get("package") for r in data["priced_rows"]):
            subset=[r for r in data["priced_rows"] if r.get("package")==group]
            def subtotal(pred): return float(sum((money(r["extended_total"]) for r in subset if pred(r)),Decimal(0)))
            packages.append([group,subtotal(lambda r:r["category"]=="signage" and r.get("role")=="base"),subtotal(lambda r:r["category"]=="signage" and r.get("role")!="base"),*[subtotal(lambda r,k=k:r["category"]==k) for k in ("shipping","installation","permitting")],subtotal(lambda r:True)])
        for i in range(1,8): packages.column_dimensions[get_column_letter(i)].width=24
        for c in packages[1]: c.font=Font(bold=True,color="FFFFFF");c.fill=PatternFill("solid",fgColor="23435C")
        for r in packages.iter_rows(min_row=2,min_col=2):
            for c in r: c.number_format='"$"#,##0.00'
    if data.get("exclusions"):
        ex=book.create_sheet("Scope exclusions")
        ex.append(["ID","Package","Page","Sign type","Source header","Exclusion note","Status"])
        included={r.get("exclusion_id") for r in rows if r.get("role")=="exclusion"}
        for idx,x in enumerate(data["exclusions"],2):
            for col,val in enumerate([x.get("exclusion_id"),x["package"],x["page"],x["code"],x["source_header"],x["source_note"],
                     "Conflict: priced" if x.get("priced_conflict") else ("Included, no price" if x.get("exclusion_id") in included else "Review required")],1):
                if isinstance(val,str): text_cell(ex.cell(idx,col),val)
                else: ex.cell(idx,col).value=val
        for col,width in enumerate([12,22,10,16,48,65,27],1): ex.column_dimensions[get_column_letter(col)].width=width
        for c in ex[1]: c.font=Font(bold=True,color="FFFFFF");c.fill=PatternFill("solid",fgColor="23435C")
        ex.freeze_panes="D2";ex.auto_filter.ref=ex.dimensions
    book.save(output_path)
    return {"document_type": document_type, "destination_sheet": sheet_name,
            "paste_range": f"B2:E{len(rows)+1}", "destination_start": f"B{dest_row}",
            "sign_count":len(priced), "held_options":len(held), "alternate_rows":len(alternates), "all_source_priced_total":float(parsed_total), "source_project_id": data.get("project_id"),
            "rounded_sign_subtotal":float(rounded_total), "source_total":source_total,
            "shipping":round_dollar(services["shipping"]), "installation":None if data.get("installation_tbd") else round_dollar(services["installation"]),
            "permitting":None if data.get("permitting_tbd") else round_dollar(services["permitting"]), "warnings":warnings}
