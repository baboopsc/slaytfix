"""
PPTX animasyon bolucu.

Her slayttaki "tiklayinca gel / tiklayinca kaybol" animasyonlarini okur ve
her tiklama adimini ayri bir slayt olarak kaydeder. Boylece PDF'e
cevrildiginde fotograflar yazilarin ustune binmez.
"""
import io
import zipfile
from copy import deepcopy

from lxml import etree

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
SLIDE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
NOTES_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
SLIDE_CT = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"

MAX_UNZIPPED = 600 * 1024 * 1024  # zip bombasina karsi sinir

PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True)


def _parse(data):
    return etree.fromstring(data, PARSER)


def _dump(root):
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


# ---------------------------------------------------------------------------
# Animasyonlari okuma
# ---------------------------------------------------------------------------
def _effects_in(node):
    """Bir tiklama grubundaki giris/cikis efektlerini sirayla dondurur."""
    effects = []
    for ctn in node.iter("{%s}cTn" % NS["p"]):
        cls = ctn.get("presetClass")
        if cls not in ("entr", "exit"):
            continue
        tgt = ctn.find(".//p:spTgt", NS)
        if tgt is None:
            continue
        # Paragraf paragraf gelen yazilar (txEl): yaziyi hep gosteriyoruz
        if tgt.find("p:txEl", NS) is not None:
            continue
        effects.append((cls, tgt.get("spid")))
    return effects


def _first_node_type(node):
    for ctn in node.iter("{%s}cTn" % NS["p"]):
        nt = ctn.get("nodeType")
        if nt in ("clickEffect", "withEffect", "afterEffect"):
            return nt
    return None


def get_steps(slide_root):
    """
    Slaytin tiklama adimlarini dondurur: [[(cls, spid), ...], ...]
    steps[0] = slayt acilinca kendiliginden olanlar.
    """
    main = slide_root.find(".//p:timing//p:cTn[@nodeType='mainSeq']", NS)
    if main is None:
        return []
    child_list = main.find("p:childTnLst", NS)
    if child_list is None:
        return []

    steps = [[]]
    for group in child_list.findall("p:par", NS):
        effects = _effects_in(group)
        if _first_node_type(group) == "clickEffect":
            steps.append(effects)
        else:  # tiklamadan, otomatik calisan grup -> onceki adima ekle
            steps[-1].extend(effects)
    return steps


def compute_hidden_sets(steps):
    """Her adim icin gizlenecek sekil id'lerini hesaplar (ardisik tekrarlar atilir)."""
    first_event = {}
    for step in steps:
        for cls, spid in step:
            first_event.setdefault(spid, cls)

    # Ilk olayi "giris" olan sekiller baslangicta gorunmez
    hidden = {spid for spid, cls in first_event.items() if cls == "entr"}

    states = []
    for step in steps:
        for cls, spid in step:
            if cls == "entr":
                hidden.discard(spid)
            else:
                hidden.add(spid)
        frozen = frozenset(hidden)
        if not states or states[-1] != frozen:
            states.append(frozen)
    return states


# ---------------------------------------------------------------------------
# Slayt duzenleme
# ---------------------------------------------------------------------------
def _remove_shape(root, spid):
    tree = root.find(".//p:cSld/p:spTree", NS)
    if tree is None:
        return
    for cnv in tree.xpath(".//p:cNvPr[@id=$i]", namespaces=NS, i=spid):
        shape = cnv.getparent().getparent()  # cNvPr -> nvXxPr -> sekil
        if shape is None or shape.getparent() is None:
            continue
        parent = shape.getparent()
        # mc:AlternateContent icindeyse tamamini sil (Fallback da kalmasin)
        if parent.tag in ("{%s}Choice" % NS["mc"], "{%s}Fallback" % NS["mc"]):
            alt = parent.getparent()
            if alt is not None and alt.getparent() is not None:
                alt.getparent().remove(alt)
        else:
            parent.remove(shape)


def make_state_slide(slide_root, hidden):
    root = deepcopy(slide_root)
    for spid in hidden:
        _remove_shape(root, spid)
    timing = root.find("p:timing", NS)
    if timing is not None:
        root.remove(timing)
    return root


# ---------------------------------------------------------------------------
# Ana fonksiyon
# ---------------------------------------------------------------------------
def split_animations(pptx_bytes):
    """pptx baytlarini alir, animasyon adimlari bolunmus pptx baytlari dondurur."""
    zin = zipfile.ZipFile(io.BytesIO(pptx_bytes))
    if sum(i.file_size for i in zin.infolist()) > MAX_UNZIPPED:
        raise ValueError("Dosya cok buyuk.")
    files = {i.filename: zin.read(i.filename) for i in zin.infolist() if not i.is_dir()}

    pres = _parse(files["ppt/presentation.xml"])
    pres_rels = _parse(files["ppt/_rels/presentation.xml.rels"])
    ctypes = _parse(files["[Content_Types].xml"])

    rel_target = {rel.get("Id"): rel.get("Target") for rel in pres_rels}
    sld_list = pres.find("p:sldIdLst", NS)
    if sld_list is None:
        return pptx_bytes, 0

    next_sld_id = max(int(s.get("id")) for s in sld_list) + 1
    rid_num = 1000
    used_rids = set(rel_target)
    slide_num = 1
    existing = set(files)
    added_pages = 0

    for sld in list(sld_list):
        rid = sld.get("{%s}id" % NS["r"])
        target = rel_target[rid].lstrip("/")
        path = target if target.startswith("ppt/") else "ppt/" + target
        rels_path = path.rsplit("/", 1)[0] + "/_rels/" + path.rsplit("/", 1)[1] + ".rels"

        slide_root = _parse(files[path])
        states = compute_hidden_sets(get_steps(slide_root))
        if not states:
            continue

        # 1. adim: orijinal dosyanin yerine yazilir
        files[path] = _dump(make_state_slide(slide_root, states[0]))

        insert_after = sld
        for hidden in states[1:]:
            while "ppt/slides/slide%d.xml" % slide_num in existing:
                slide_num += 1
            new_path = "ppt/slides/slide%d.xml" % slide_num
            existing.add(new_path)
            files[new_path] = _dump(make_state_slide(slide_root, hidden))

            # iliskiler: notlar haric aynisi
            if rels_path in files:
                rels = _parse(files[rels_path])
                for rel in list(rels):
                    if rel.get("Type") == NOTES_REL_TYPE:
                        rels.remove(rel)
                files["ppt/slides/_rels/slide%d.xml.rels" % slide_num] = _dump(rels)

            etree.SubElement(ctypes, "{%s}Override" % CT_NS,
                             PartName="/" + new_path, ContentType=SLIDE_CT)

            while "rId%d" % rid_num in used_rids:
                rid_num += 1
            new_rid = "rId%d" % rid_num
            used_rids.add(new_rid)
            etree.SubElement(pres_rels, "{%s}Relationship" % REL_NS,
                             Id=new_rid, Type=SLIDE_REL_TYPE,
                             Target="slides/slide%d.xml" % slide_num)

            new_sld = etree.Element("{%s}sldId" % NS["p"], nsmap={"r": NS["r"]})
            new_sld.set("id", str(next_sld_id))
            new_sld.set("{%s}id" % NS["r"], new_rid)
            next_sld_id += 1
            insert_after.addnext(new_sld)
            insert_after = new_sld
            added_pages += 1

    files["ppt/presentation.xml"] = _dump(pres)
    files["ppt/_rels/presentation.xml.rels"] = _dump(pres_rels)
    files["[Content_Types].xml"] = _dump(ctypes)

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        # [Content_Types].xml ilk sirada olmali
        zout.writestr("[Content_Types].xml", files.pop("[Content_Types].xml"))
        for name, data in files.items():
            zout.writestr(name, data)
    return out.getvalue(), added_pages
