"""Собрать PowerPoint из принятого макета: python build_pptx.py design.json result.pptx."""

import argparse
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr
from zipfile import ZipFile, ZIP_DEFLATED


from design_model import read_design, make_states


P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = f'xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}"'
OPC = "http://schemas.openxmlformats.org/package/2006"
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
GROUP = ('<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
         '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
         '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>')


def fill(color, opacity=1):
    if opacity == 0:
        return '<a:noFill/>'
    alpha = f'<a:alpha val="{round(100000*opacity)}"/>' if opacity < 1 else ''
    return f'<a:solidFill><a:srgbClr val="{color}">{alpha}</a:srgbClr></a:solidFill>'


def relationships(entries):
    parts = ''.join(f'<Relationship Id="{rid}" Type="{R}/{kind}" Target={quoteattr(target)}/>'
                    for rid, kind, target in entries)
    return f'<Relationships xmlns="{OPC}/relationships">{parts}</Relationships>'


def timing(actions):
    if not actions:
        return ""
    # A simultaneous Appear for each overlay object, all started by the same
    # shape click. Independent interactive sequences preserve other triggers.
    ids = iter(range(2,1000000))
    zero = '<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
    def group(node_attrs,children):
        return (f'<p:par><p:cTn id="{next(ids)}" {node_attrs}>{zero}<p:childTnLst>'
                f'{children}</p:childTnLst></p:cTn></p:par>')
    sequences = []
    for button,targets in actions:
        seq_id = next(ids)
        effects = []
        for idx,target in enumerate(targets):
            behavior = (f'<p:set><p:cBhvr><p:cTn id="{next(ids)}" dur="1" fill="hold">{zero}</p:cTn>'
                        f'<p:tgtEl><p:spTgt spid="{target}"/></p:tgtEl><p:attrNameLst>'
                        '<p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
                        '<p:to><p:strVal val="visible"/></p:to></p:set>')
            kind = 'withEffect' if idx else 'clickEffect'
            effects.append(group(f'presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="{kind}"',behavior))
        bundle = group('fill="hold"',group('fill="hold"',"".join(effects)))
        on_click = f'<p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{button}"/></p:tgtEl></p:cond>'
        sequences.append(f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="{seq_id}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">'
                         f'<p:stCondLst>{on_click}</p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>'
                         f'<p:childTnLst>{bundle}</p:childTnLst></p:cTn><p:nextCondLst>{on_click}</p:nextCondLst></p:seq>')
    return ('<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">'
            '<p:childTnLst>' + ''.join(sequences) + '</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>')


class Slide:
    def __init__(self, state, media):
        self.name = state["name"]
        self.background = state["background"][1:]
        self.shapes = []
        self.links = []
        self.media = []
        actions = []
        ids = {obj["id"]:i for i,obj in enumerate(state["objects"],2)}
        for obj in state["objects"]:
            ident = ids[obj["id"]]
            if obj["type"] == "image":
                rid = f"rIdImage{len(self.media)+1}"
                self.media.append((rid,media[obj["src"]]))
                self.shapes.append(self.picture(obj,ident,rid))
            else:
                self.shapes.append(self.shape(obj,ident))
            if obj["reveal"]:
                actions.append((ident,[ids[name] for name in obj["targets"]]))
        self.animation = timing(actions)

    @staticmethod
    def position(obj):
        x,y,w,h = [round(obj[a]*12700) for a in ("x","y","w","h")]
        return f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'

    def picture(self,obj,ident,rid):
        return (f'<p:pic><p:nvPicPr><p:cNvPr id="{ident}" name={quoteattr(obj["id"])} descr={quoteattr(obj["alt"])}/>'
                '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
                f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                f'<p:spPr>{self.position(obj)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')

    def shape(self,obj,ident):
        hyperlink = ""
        if obj["link"]:
            rid = f"rIdJump{len(self.links)+1}"
            self.links.append((rid,obj["link"]))
            hyperlink = f'<a:hlinkClick r:id="{rid}" action="ppaction://hlinksldjump"/>'
        geom = "roundRect" if obj["radius"]=="round" else "rect"
        alignment = {"left":"l","center":"ctr","right":"r"}[obj["align"]]
        props = f'lang="ru-RU" sz="{round(obj["size"]*100)}" b="{int(obj["bold"])}"'
        fg, bg = obj["ink"][1:], obj["fill"][1:]
        paragraphs = []
        for line in obj["text"].split("\n"):
            run = (f'<a:r><a:rPr {props}>{fill(fg)}<a:latin typeface={quoteattr(obj["font"])}/></a:rPr>'
                   f'<a:t>{escape(line)}</a:t></a:r>') if line else ""
            paragraphs.append(f'<a:p><a:pPr algn="{alignment}"/>{run}<a:endParaRPr {props}/></a:p>')
        pad = round(obj["pad"]*12700)
        return (f'<p:sp><p:nvSpPr><p:cNvPr id="{ident}" name={quoteattr(obj["id"])}>{hyperlink}</p:cNvPr>'
                f'<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{self.position(obj)}'
                f'<a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>{fill(bg,obj["opacity"])}<a:ln><a:noFill/></a:ln></p:spPr>'
                f'<p:txBody><a:bodyPr anchor="ctr" wrap="square" lIns="{pad}" rIns="{pad}" tIns="0" bIns="0"/>'
                f'<a:lstStyle/>{"".join(paragraphs)}</p:txBody></p:sp>')

    def xml(self):
        return (f'<p:sld {NS}><p:cSld name={quoteattr(self.name)}><p:bg><p:bgPr>{fill(self.background)}'
                f'</p:bgPr></p:bg><p:spTree>{GROUP}{"".join(self.shapes)}</p:spTree></p:cSld>'
                '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr><p:transition advClick="0"/>'
                f'{self.animation}</p:sld>')


def theme(custom, page):
    # Shape colours are explicit. Set Office's theme swatches from the same palette.
    values = [value.lstrip("#").upper() for value in custom.values()]
    ink = custom.get("ink","#222222").lstrip("#")
    colors = dict(dk1=ink,lt1="FFFFFF",dk2=ink,lt2=page)
    for idx in range(6):
        colors[f"accent{idx+1}"] = values[idx % len(values)] if values else ink
    colors.update(hlink=colors["accent1"],folHlink=colors["accent2"])
    palette = ''.join(f'<a:{key}><a:srgbClr val="{value}"/></a:{key}>' for key,value in colors.items())
    faces = '<a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/>'
    color = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    lines = ''.join(f'<a:ln w="{width}">{color}<a:prstDash val="solid"/></a:ln>' for width in (9525, 19050, 28575))
    effects = '<a:effectStyle><a:effectLst/></a:effectStyle>' * 3
    return (f'<a:theme xmlns:a="{A}" name="Макет"><a:themeElements><a:clrScheme name="Макет">{palette}</a:clrScheme>'
            f'<a:fontScheme name="Arial"><a:majorFont>{faces}</a:majorFont><a:minorFont>{faces}</a:minorFont></a:fontScheme>'
            f'<a:fmtScheme name="Простая"><a:fillStyleLst>{color * 3}</a:fillStyleLst><a:lnStyleLst>{lines}</a:lnStyleLst>'
            f'<a:effectStyleLst>{effects}</a:effectStyleLst><a:bgFillStyleLst>{color * 3}</a:bgFillStyleLst></a:fmtScheme>'
            '</a:themeElements></a:theme>')


def build(design_path, path):
    data = read_design(design_path)
    states = make_states(data)
    images = sorted({obj["src"] for state in states.values() for obj in state["objects"] if obj["type"]=="image"})
    media = {src:f"image{n}{Path(src).suffix.lower()}" for n,src in enumerate(images,1)}
    slides = {key:Slide(state,media) for key,state in states.items()}
    numbers = {key: idx for idx, key in enumerate(slides, 1)}
    layout_path = "../slideLayouts/slideLayout1.xml"
    master_path = "../slideMasters/slideMaster1.xml"
    tree = f'<p:cSld><p:spTree>{GROUP}</p:spTree></p:cSld>'
    remap = '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
    color_map = ('<p:clrMap accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5"'
                 ' accent6="accent6" bg1="lt1" bg2="lt2" tx1="dk1" tx2="dk2" hlink="hlink" folHlink="folHlink"/>')
    slide_ids = ''.join(f'<p:sldId id="{255+i}" r:id="rId{i+2}"/>' for i in numbers.values())
    parts = {
        "_rels/.rels": relationships([("rId1", "officeDocument", "ppt/presentation.xml")]),
        "ppt/presentation.xml": (f'<p:presentation {NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/>'
            f'</p:sldMasterIdLst><p:sldIdLst>{slide_ids}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/>'
            '<p:notesSz cx="6858000" cy="9144000"/></p:presentation>'),
        "ppt/_rels/presentation.xml.rels": relationships(
            [("rId1", "slideMaster", "slideMasters/slideMaster1.xml"), ("rId2", "presProps", "presProps.xml")]
            + [(f"rId{i+2}", "slide", f"slides/slide{i}.xml") for i in numbers.values()]),
        "ppt/presProps.xml": (f'<p:presentationPr {NS}><p:showPr showAnimation="1" useTimings="0">'
            '<p:kiosk restart="2147483647"/><p:sldAll/></p:showPr></p:presentationPr>'),
        "ppt/slideMasters/slideMaster1.xml": (f'<p:sldMaster {NS}>{tree}{color_map}<p:sldLayoutIdLst>'
            '<p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>'),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": relationships(
            [("rId1", "slideLayout", layout_path), ("rId2", "theme", "../theme/theme1.xml")]),
        "ppt/slideLayouts/slideLayout1.xml": f'<p:sldLayout {NS} type="blank" preserve="1">{tree}{remap}</p:sldLayout>',
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": relationships([("rId1", "slideMaster", master_path)]),
        "ppt/theme/theme1.xml": theme(data["palette"],next(iter(states.values()))["background"][1:]),
    }
    types = {"ppt/presentation.xml":"presentation.main", "ppt/presProps.xml":"presProps",
             "ppt/slideMasters/slideMaster1.xml":"slideMaster", "ppt/slideLayouts/slideLayout1.xml":"slideLayout"}
    for key, slide in slides.items():
        number = numbers[key]
        slide_path = f"ppt/slides/slide{number}.xml"
        parts[slide_path] = slide.xml()
        parts[f"ppt/slides/_rels/slide{number}.xml.rels"] = relationships(
            [("rId1","slideLayout",layout_path)]
            + [(rid, "slide", f"slide{numbers[target]}.xml") for rid, target in slide.links]
            + [(rid, "image", f"../media/{name}") for rid,name in slide.media])
        types[slide_path] = "slide"
    overrides = ''.join(f'<Override PartName="/{key}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.{kind}+xml"/>'
                        for key, kind in types.items())
    parts["[Content_Types].xml"] = (f'<Types xmlns="{OPC}/content-types"><Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="jpg" ContentType="image/jpeg"/><Default Extension="jpeg" ContentType="image/jpeg"/>'
        '<Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
        f'{overrides}</Types>')
    path.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        for src,name in media.items():
            archive.write(data["_root"]/src, f"ppt/media/{name}")
        for name, xml in parts.items():
            archive.writestr(name, (XML + xml).encode("utf-8"))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Собрать редактируемое упражнение для PowerPoint")
    parser.add_argument("design", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    if args.output.suffix.lower() != ".pptx":
        parser.error("Укажи имя выходного файла с расширением .pptx")
    try:
        build(args.design, args.output)
    except (OSError,ValueError,KeyError) as error:
        parser.exit(1,f"Ошибка сборки: {error}\n")
    print(args.output.resolve())
