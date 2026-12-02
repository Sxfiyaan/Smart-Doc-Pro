"""Modify native Excel comment threads without reserializing worksheet contents."""
import posixpath
from datetime import datetime, timezone
from uuid import uuid4
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree as ET
from openpyxl.utils.cell import coordinate_to_tuple

THREAD = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
TYPE = "http://schemas.openxmlformats.org/package/2006/content-types"
MS = "http://schemas.microsoft.com/office/2017/10/relationships/"


def guid():
    return "{" + str(uuid4()).upper() + "}"


def edit_thread(path, spec):
    ref=spec.cell.replace("$","").upper()
    row,col=coordinate_to_tuple(ref)
    if not 1<=row<=1048576 or not 1<=col<=16384:
        raise ValueError("Invalid Excel address")
    with ZipFile(path) as src:
        changed={}
        names=set(src.namelist())
        def xml(name, tag):
            if name not in changed:
                changed[name]=ET.fromstring(src.read(name)) if name in names else ET.Element(tag,nsmap={None:tag[1:].split("}")[0]})
            return changed[name]
        def rels(owner):
            name=posixpath.join(posixpath.dirname(owner),"_rels",posixpath.basename(owner)+".rels")
            return xml(name,f"{{{REL}}}Relationships")
        def target(owner,rel):
            return posixpath.normpath(posixpath.join(posixpath.dirname(owner),rel.get("Target"))).lstrip("/")
        def related(owner, key, prefix, root, content):
            rs=rels(owner)
            for rel in rs:
                if rel.get("Type")==MS+key:
                    return xml(target(owner,rel),f"{{{THREAD}}}{root}")
            i=1
            while f"{prefix}{i}.xml" in names|changed.keys(): i+=1
            name=f"{prefix}{i}.xml"
            ET.SubElement(rs,f"{{{REL}}}Relationship",Id="rId"+uuid4().hex,Type=MS+key,Target="/"+name)
            ET.SubElement(xml("[Content_Types].xml",f"{{{TYPE}}}Types"),f"{{{TYPE}}}Override",
                          PartName="/"+name,ContentType="application/vnd.ms-excel."+content+"+xml")
            return xml(name,f"{{{THREAD}}}{root}")
        book="xl/workbook.xml"
        sheet=next((e for e in ET.fromstring(src.read(book)).findall(".//{*}sheet") if e.get("name")==spec.sheet),None)
        if sheet is None: raise ValueError("Worksheet not found")
        sheetpart=next(target(book,r) for r in rels(book) if r.get("Id")==sheet.get(f"{{{DOC}}}id"))
        for rel in rels(sheetpart):
            if rel.get("Type","").endswith("/comments"):
                legacy=ET.fromstring(src.read(target(sheetpart,rel)))
                # Excel may also store compatibility notes for existing threads.
                if spec.action=="add" and any(c.get("ref")==ref for c in legacy.findall(".//{*}comment")):
                    raise ValueError("Cell already has a note or comment")
        threads=related(sheetpart,"threadedComment","xl/threadedComments/threadedComment","ThreadedComments","threadedcomments")
        root=next((e for e in threads if e.get("ref")==ref and not e.get("parentId")),None)
        if spec.action=="resolve":
            if root is None: raise ValueError("Cell has no comment thread")
            root.set("done","1")
        else:
            if spec.action=="add" and root is not None: raise ValueError("Cell already has a thread")
            if spec.action=="reply" and (root is None or root.get("done") in {"1","true"}):
                raise ValueError("Select an open comment thread")
            if not spec.text.strip() or not spec.author.strip(): raise ValueError("Supply text and an author")
            persons=related(book,"person","xl/persons/person","personList","person")
            person=next((e for e in persons if e.get("displayName")==spec.author),None)
            if person is None:
                person=ET.SubElement(persons,f"{{{THREAD}}}person",displayName=spec.author,id=guid())
            attrs={"ref":ref,"id":guid(),"personId":person.get("id"),"dT":datetime.now(timezone.utc).isoformat(timespec="milliseconds").replace("+00:00","Z")}
            if root is not None: attrs["parentId"]=root.get("id")
            ET.SubElement(ET.SubElement(threads,f"{{{THREAD}}}threadedComment",attrs),f"{{{THREAD}}}text").text=spec.text
        temp=path.with_name(uuid4().hex+".xlsx")
        try:
            with ZipFile(temp,"w",ZIP_DEFLATED) as dest:
                for entry in src.infolist():
                    if entry.filename not in changed: dest.writestr(entry,src.read(entry))
                for n,el in changed.items(): dest.writestr(n,ET.tostring(el,encoding="UTF-8",xml_declaration=True))
        except BaseException:
            temp.unlink(missing_ok=True)
            raise
    try:
        temp.replace(path)
    finally:
        temp.unlink(missing_ok=True)
