"""Layout-aware priced-row extraction, with original wording/page provenance."""
import re

PRICE_ROW = re.compile(r"^\s*(.*?)\s+(\d+(?:\.\d+)?)\s*\$\s*(-?[\d,]+(?:\.\d+)?)\s*\$\s*(-?[\d,]+(?:\.\d+)?)\s*$")
GROUP = re.compile(r"^(?:SITE|ECCLES|1951(?:\s*[-–]\s*Parking)?|PARKING|.+\bPACKAGE)$",re.I)
CODE = re.compile(r"^([A-Za-z][A-Za-z0-9./_-]*)(?:\s*[-–—]\s*|\s+(?=\())")
BASE = re.compile(r"\bas spec['’]?d\b",re.I)
ALT = re.compile(r"\b(?:alternate|alt option|ve option|screen(?:ed|\s+printed)|full enclosure|acrylic vs glass|code compliant)\b",re.I)
def decode_label(label):
    m=CODE.match(label)
    if m:
        return m.group(1),label[m.end():].strip()
    if re.fullmatch(r"[A-Za-z][A-Za-z0-9./_-]*",label):
        return label,""
    return "",label

def extract_layout(reader, exclusions=None):
    priced=[]; sign_rows=[]; group="Ungrouped"; headers={}; last_base=None; last_group=""; notes=[]; active_header=None; candidate=None
    for page_number,page in enumerate(reader.pages,1):
        lines=(page.extract_text(extraction_mode="layout") or "").splitlines()
        for index,line in enumerate(lines):
            title=line.strip()
            if GROUP.fullmatch(title) and len(title)<100 and not line.startswith(" "):
                group=title; headers={}; last_base=None; notes=[];active_header=None;candidate=None
                continue
            m=PRICE_ROW.match(line)
            if not m:
                if title.startswith("*") and not title.startswith("***"):
                    notes.append(title)
                # Only capture actual left-aligned sign headers, not materials
                # or lines with dimensions in further columns.
                if not line.startswith(" ") and not re.search(r"\s{3,}",line.strip()):
                    code,desc=decode_label(title)
                    if code and desc and (any(c.isdigit() for c in code) or code.isupper()):
                        headers[code.casefold()]=desc
                        active_header={"code":code,"description":desc,"source_header":title,"package":group,"page":page_number}
                        candidate=None
                if (active_header and re.search(r"(?i)\b(?:not included in boyd scope|not in (?:boyd )?scope|removed from scope|declined to bid|not to be handled by boyd|excluded from boyd scope)\b",title)):
                    if exclusions is not None and candidate is None:
                        candidate={**active_header,"source_note":title.lstrip("* ").strip(),"note_page":page_number,"priced_conflict":False}
                        exclusions.append(candidate)
                continue
            label=m[1].strip()
            # A long description can wrap below the row of prices.
            if label.count("(")>label.count(")") and index+1<len(lines):
                next_line=lines[index+1]
                continuation=next_line.strip()
                if next_line.startswith(" ") and continuation and not continuation.startswith("*") and not re.search(r"\s{3,}|\$",continuation):
                    label+=" "+continuation
            qty=float(m[2]); qty=int(qty) if qty.is_integer() else qty
            unit=float(m[3].replace(",","")); extended=float(m[4].replace(",",""))
            category="signage"
            if re.fullmatch(r"(?:packing\s*/\s*crating|shipping|shipping\s*&\s*crating|crating|freight)",label,re.I): category="shipping"
            elif re.fullmatch(r"installation(?:\s*[-–]\s*(?:mobilization.*|onsite labor.*))?",label,re.I): category="installation"
            elif re.fullmatch(r"permitting|permit(?: fees?)?",label,re.I): category="permitting"
            row={"fabrication_notes":"\n".join(notes),"description":label,"sign_type":label,"qty":qty,"unit_price":unit,"extended_total":extended,"package":group,"page":page_number,"category":category}
            if category=="signage":
                code,desc=decode_label(label)
                if candidate and candidate["code"].casefold()==code.casefold():
                    candidate["priced_conflict"]=True
                primary=BASE.search(label)
                same=bool(last_base and code and code.casefold()==last_base["code"].casefold() and qty==last_base["qty"])
                option=bool(ALT.search(label) or re.search(r"\boption\b",label,re.I))
                if not primary and (same and option or (ALT.search(label) and not re.search(r"\bcode compliant\b",label,re.I))):
                    role="alternate" if same else "review"
                elif not primary and re.search(r"\boption\s*[-–]",label,re.I) and last_base and not same:
                    role="review"
                else: role="base"
                row.update(code=code, summary=(headers.get(code.casefold(),"")+" "+desc).strip() if desc.startswith("(") and headers.get(code.casefold()) else desc or headers.get(code.casefold(),"") or label, role=role)
                # Repeated same code with distinct non-option wording stays in base.
                if role=="base":
                    last_base=row
                if last_group!=group:
                    if group!="Ungrouped": sign_rows.append({"sign_type":group,"qty":None,"unit_price":None,"extended_total":None,"package":group})
                    last_group=group
                sign_rows.append(row)
            priced.append(row)
            notes=[];candidate=None
    return priced,sign_rows
