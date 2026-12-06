"""Publish an editable learning-profile PPTX to a single-SCO SCORM 1.2 ZIP.

Python 3.8+ / standard library. Usage: python pack_scorm.py accepted.pptx course.zip
"""

import argparse
import base64
import hashlib
import html
import os
import posixpath
import re
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
RID = "{%s}id" % NS["r"]


def find(node, path):
    return node.find(path, NS) if node is not None else None


def all_nodes(node, path):
    return node.findall(path, NS) if node is not None else []


def short_tag(node):
    return node.tag.rsplit("}", 1)[-1]


def attr(node, key, default=None):
    return node.get(key, default) if node is not None else default


def escaped(value):
    return html.escape(str(value), quote=True)


def px(emu):
    return float(emu) / 9525


def children_allowed(node, allowed, where):
    for child in node if node is not None else ():
        if short_tag(child) not in allowed:
            raise ValueError(f"{where}: вне учебного профиля — {short_tag(child)}.")


def xml_part(package, path):
    return ET.fromstring(package.read(path))


def relationships(package, part):
    directory, filename = posixpath.split(part)
    relpart = posixpath.join(directory, "_rels", filename + ".rels")
    if relpart not in package.namelist():
        return {}
    resolved = {}
    for entry in xml_part(package, relpart):
        if entry.get("TargetMode") != "External":
            target = posixpath.normpath(posixpath.join(directory, entry.attrib["Target"])).lstrip("/")
            resolved[entry.attrib["Id"]] = target
    return resolved


def solid(node, fallback):
    if find(node, "a:noFill") is not None:
        return "transparent"
    fill = find(node, "a:solidFill")
    if fill is None:
        return fallback
    color = find(fill, "a:srgbClr")
    if color is None or not re.fullmatch(r"[a-fA-F0-9]{6}", color.get("val", "")) or any(short_tag(item) != "alpha" for item in color):
        raise ValueError("Нужен цвет RGB с постоянной прозрачностью.")
    rgb = color.attrib["val"]
    alpha = find(color, "a:alpha")
    if alpha is None:
        return "#" + rgb
    opacity = int(alpha.attrib["val"]) / 100000
    if not 0 <= opacity <= 1:
        raise ValueError("Значение прозрачности вне диапазона.")
    r,g,b = (int(rgb[i:i+2],16) for i in (0,2,4))
    return f"rgba({r},{g},{b},{opacity:g})"


def render_paragraph(p, list_style):
    pp = find(p, "a:pPr")
    children_allowed(pp, {"defRPr", "lnSpc", "spcBef", "spcAft", "extLst"}, "Абзац")
    level = int(attr(pp, "lvl", "0")) + 1
    base_p = find(list_style, f"a:lvl{level}pPr")
    align = attr(pp, "algn", attr(base_p, "algn", "l"))
    alignments = {"l": "left", "ctr": "center", "r": "right", "just": "justify"}
    if align not in alignments:
        raise ValueError(f"Выравнивание {align} вне учебного профиля.")
    defaults = [find(base_p, "a:defRPr"), find(pp, "a:defRPr")]
    spans = []
    children_allowed(p, {"pPr", "r", "br", "endParaRPr"}, "Текст абзаца")
    for run in p:
        if short_tag(run) == "br":
            spans.append("<br>")
        if short_tag(run) != "r":
            continue
        properties = {}
        color = "#222222"
        for style in defaults + [find(run, "a:rPr")]:
            if style is not None:
                children_allowed(style, {"solidFill", "latin", "ea", "cs", "sym", "extLst"}, "Текст")
                properties.update(style.attrib)
                color = solid(style, color)
                face = find(style, "a:latin")
                if face is not None:
                    properties["typeface"] = face.get("typeface", "")
        font = properties.get("typeface", "Arial")
        if not re.fullmatch(r"[\w .-]+", font):
            font = "Arial"
        size = float(properties.get("sz", 1800)) / 100 * 96 / 72
        css = (f'font-size:{size:g}px;font-family:\'{font}\',Arial,sans-serif;color:{color};'
               f'font-weight:{"bold" if properties.get("b") in ("1","true") else "normal"};'
               f'font-style:{"italic" if properties.get("i") in ("1","true") else "normal"}')
        txt = find(run, "a:t")
        spans.append(f'<span style="{escaped(css)}">{escaped(txt.text or "") if txt is not None else ""}</span>')
    return f'<div style="text-align:{alignments[align]}">{"".join(spans) or "<br>"}</div>'


def reveal_actions(slide):
    timing = find(slide, "p:timing")
    if timing is None:
        return {}
    effects = all_nodes(timing, ".//p:cBhvr") + all_nodes(timing, ".//p:cMediaNode")
    captured = set()
    actions = {}
    for seq in all_nodes(timing, ".//p:cTn[@nodeType='interactiveSeq']"):
        trigger = find(seq, "p:stCondLst/p:cond[@evt='onClick']/p:tgtEl/p:spTgt")
        sets = all_nodes(seq, ".//p:set")
        if trigger is None or not sets:
            raise ValueError("Нужна кнопка и эффект «Появление» по щелчку.")
        source_id = trigger.attrib["spid"]
        if source_id in actions:
            raise ValueError("Раздели последовательные группы действий на разные кнопки.")
        # The export implements simultaneous, instantaneous entrances only.
        # Do not silently flatten custom delays, animation chains, or exit effects.
        presets = [n for n in all_nodes(seq,".//p:cTn") if "presetClass" in n.attrib]
        if len(presets)!=len(sets) or any(n.get("presetClass")!="entr" or n.get("presetID")!="1" for n in presets):
            raise ValueError("Поддерживаются только эффекты «Появление» выбранной кнопки.")
        children = find(seq,"p:childTnLst")
        if any(c.get("delay","0") != "0" or c.get("evt") for c in all_nodes(children,".//p:cond")):
            raise ValueError("Отложенные или последовательные эффекты вне профиля.")
        if len(sets)>1 and sum(n.get("nodeType")=="clickEffect" for n in presets)>1:
            raise ValueError("Элементы одного окна должны появляться вместе.")
        targets = []
        for effect in sets:
            behavior = find(effect, "p:cBhvr")
            prop = find(behavior, "p:attrNameLst/p:attrName")
            target = find(behavior, "p:tgtEl/p:spTgt")
            value = find(effect, "p:to/p:strVal")
            if prop is None or prop.text != "style.visibility" or attr(value, "val") != "visible" or target is None:
                raise ValueError("Вне профиля: поддержан только показ объекта по щелчку.")
            targets.append(target.attrib["spid"])
            captured.add(behavior)
        actions[source_id] = targets
    if len(captured) != len(effects) or not actions:
        raise ValueError("Вне профиля: на слайде есть неподдержанная анимация.")
    return actions


def render_image(pic, info, links, package, media):
    name = info.get("name", "Изображение")
    nv = find(pic, "p:nvPicPr/p:nvPr")
    media_tags = {"videoFile", "audioFile", "wavAudioFile", "media"}
    if nv is not None and any(short_tag(node) in media_tags for node in nv.iter()):
        raise ValueError(f"«{name}»: аудио и видео вне учебного профиля.")
    fill = find(pic, "p:blipFill")
    children_allowed(fill, {"blip", "srcRect", "stretch"}, name)
    stretch = find(fill, "a:stretch")
    if stretch is None:
        raise ValueError(f"«{name}»: поддерживается одиночное изображение без повторения.")
    for crop in (find(fill, "a:srcRect"), find(stretch, "a:fillRect")):
        if crop is not None and any(float(crop.get(k, "0")) != 0 for k in ("l", "r", "t", "b")):
            raise ValueError(f"«{name}»: изображение обрезано. Подготовь PNG/JPEG нужного размера и вставь его целиком.")
    blip = find(fill, "a:blip")
    if blip is None or blip.get("{%s}link" % NS["r"]):
        raise ValueError(f"«{name}»: вставь файл изображения в презентацию без внешней ссылки.")
    children_allowed(blip, {"extLst"}, name)
    extensions = find(blip, "a:extLst")
    if extensions is not None:
        for node in extensions.iter():
            if short_tag(node) not in {"extLst", "ext", "useLocalDpi"}:
                raise ValueError(f"«{name}»: формат или эффект изображения вне профиля ({short_tag(node)}).")
    source = links.get(blip.get("{%s}embed" % NS["r"]))
    if not source:
        raise ValueError(f"«{name}»: файл изображения отсутствует в презентации.")
    blob = package.read(source)
    if blob.startswith(b"\x89PNG\r\n\x1a\n"):
        mime = "image/png"
    elif blob.startswith(b"\xff\xd8\xff"):
        mime = "image/jpeg"
    else:
        raise ValueError(f"«{name}»: поддерживаются только встроенные PNG и JPEG.")
    if media is None:
        url = "data:"+mime+";base64,"+base64.b64encode(blob).decode("ascii")
    else:
        extension = ".jpg" if mime == "image/jpeg" else ".png"
        url = "media/"+hashlib.sha256(blob).hexdigest()[:24]+extension
        media.setdefault(url, blob)
    alt = info.get("descr") or info.get("title", "")
    return f'<img alt="{escaped(alt)}" src="{url}">'


def render_shape(sp, links, slide_indices, actions, slide_no, package, media):
    picture = short_tag(sp) == "pic"
    info = find(sp, "p:nvPicPr/p:cNvPr" if picture else "p:nvSpPr/p:cNvPr")
    if info is None:
        raise ValueError("Не удалось прочитать описание фигуры или изображения.")
    name, shape_id = info.attrib["name"], info.attrib["id"]
    properties = find(sp, "p:spPr")
    children_allowed(properties, {"xfrm", "prstGeom", "noFill", "solidFill", "ln"}, name)
    transform = find(properties, "a:xfrm")
    off, ext = find(transform, "a:off"), find(transform, "a:ext")
    if off is None or ext is None or any(attr(transform, k, "0") not in ("0","false") for k in ("rot","flipH","flipV")):
        raise ValueError(f"«{name}»: нужны явные координаты и размер, без поворота и зеркального отражения.")
    geom = attr(find(properties, "a:prstGeom"), "prst", "rect")
    if geom not in ("rect", "roundRect"):
        raise ValueError(f"«{name}»: поддерживаются только текст и прямоугольники.")
    if picture and geom != "rect":
        raise ValueError(f"«{name}»: поддерживаются прямоугольные изображения без фигурной обрезки.")
    line = find(properties, "a:ln")
    children_allowed(line, {"noFill", "solidFill", "prstDash", "round", "miter", "bevel"}, name)
    if attr(find(line, "a:prstDash"), "val", "solid") != "solid":
        raise ValueError(f"«{name}»: поддерживается только сплошной контур.")
    body = find(sp, "p:txBody")
    bp = find(body, "a:bodyPr")
    if attr(bp, "vert", "horz") != "horz" or attr(bp, "rot", "0") != "0":
        raise ValueError(f"«{name}»: повёрнутый или вертикальный текст вне профиля.")
    align = {"t":"flex-start", "ctr":"center", "b":"flex-end"}.get(attr(bp,"anchor","t"))
    if not align:
        raise ValueError(f"«{name}»: тип вертикального выравнивания вне профиля.")
    x,y,w,h = [px(value) for value in (off.attrib["x"], off.attrib["y"], ext.attrib["cx"], ext.attrib["cy"])]
    bg = solid(properties, "transparent")
    border = solid(line, "transparent")
    thickness = px(attr(line, "w", 12700)) if border != "transparent" else 0
    pad = " ".join(f"{px(attr(bp, k, default)):g}px" for k,default in (("tIns",45720),("rIns",91440),("bIns",45720),("lIns",91440)))
    if picture:
        pad = "0"
    css = (f"left:{x:g}px;top:{y:g}px;width:{w:g}px;height:{h:g}px;background:{bg};"
           f"border:{thickness:g}px solid {border};padding:{pad};justify-content:{align};"
           f"border-radius:{min(w,h)/6 if geom=='roundRect' else 0:g}px")
    attrs = [f'id="s{slide_no}-{escaped(shape_id)}"', f'style="{escaped(css)}"']
    targets = {item for group in actions.values() for item in group}
    attrs.append(f'data-object="{escaped(name)}"')
    if shape_id in targets:
        attrs += ["hidden", 'data-reveal-target="1"']
    if attr(info,"hidden","0") in ("1","true") and shape_id not in targets:
        attrs.append("hidden")
    tag = "div"
    link = find(info, "a:hlinkClick")
    if link is not None and shape_id in actions:
        raise ValueError("Одна фигура одновременно ведёт на слайд и запускает анимацию.")
    if link is not None:
        destination = links.get(link.get(RID))
        if destination not in slide_indices or attr(link, "action", "ppaction://hlinksldjump") != "ppaction://hlinksldjump":
            raise ValueError(f"«{name}»: поддерживается переход на конкретный слайд презентации.")
        attrs.append(f'data-slide="{slide_indices[destination]}"')
        tag = "button"
    if shape_id in actions:
        target_id = " ".join(f"s{slide_no}-{escaped(item)}" for item in actions[shape_id])
        attrs.extend([f'data-reveal="{target_id}"', f'aria-controls="{target_id}"', 'aria-expanded="false"'])
        tag = "button"
    if picture:
        text = render_image(sp, info, links, package, media)
    else:
        text = "".join(render_paragraph(p, find(body,"a:lstStyle")) for p in all_nodes(body, "a:p"))
    if tag == "button" and not "".join(t.text or "" for t in all_nodes(body,".//a:t")).strip():
        label = info.get("descr") or name
        attrs.append(f'aria-label="{escaped(label)}"')
    fragment = "<" + tag + " class=\"shape\" " + " ".join(attrs) + ">" + text + "</" + tag + ">"
    return fragment, name == "FINAL_SCREEN", shape_id


def read_presentation(package, media=None):
    presentation = "ppt/presentation.xml"
    deck = xml_part(package, presentation)
    links = relationships(package, presentation)
    parts = [links[entry.attrib[RID]] for entry in all_nodes(deck,"p:sldIdLst/p:sldId")]
    if not parts:
        raise ValueError("В презентации нет слайдов.")
    indices = {path: i for i,path in enumerate(parts)}
    size = find(deck, "p:sldSz")
    slides, finals = [], []
    for i,part in enumerate(parts):
        slide = xml_part(package, part)
        data = find(slide, "p:cSld")
        tree = find(data, "p:spTree")
        try:
            children_allowed(tree, {"nvGrpSpPr", "grpSpPr", "sp", "pic", "extLst"}, "Содержимое слайда")
            trans = find(slide, "p:transition")
            if trans is not None and (len(trans) or attr(trans, "advTm") is not None):
                raise ValueError("Анимированные и автоматические переходы вне профиля.")
            if find(slide, ".//a:hlinkMouseOver") is not None:
                raise ValueError("Переход по наведению вне профиля.")
            bg = find(data, "p:bg")
            if find(bg, "p:bgRef") is not None:
                raise ValueError("Для учебного профиля укажи цвет фона RGB.")
            bgpr = find(bg, "p:bgPr")
            children_allowed(bgpr, {"noFill","solidFill","effectLst"}, "Фон слайда")
            background = solid(bgpr, "#ffffff")
            actions = reveal_actions(slide)
            slide_links = relationships(package,part)
            shapes, ids, is_final = [], set(), False
            for sp in tree:
                if short_tag(sp) not in ("sp", "pic"):
                    continue
                fragment, mark, sid = render_shape(sp, slide_links, indices, actions, i, package, media)
                shapes.append(fragment)
                ids.add(sid)
                is_final |= mark
            if not (set(actions) | {item for group in actions.values() for item in group}) <= ids:
                raise ValueError("Триггер ссылается на отсутствующую фигуру.")
        except ValueError as exc:
            raise ValueError(f"Слайд {i+1}. {exc}") from exc
        if is_final:
            finals.append(i)
        label = attr(data, "name") or f"Слайд {i+1}"
        slides.append(f'<section class="slide" style="background:{background}" aria-label="{escaped(label)}" tabindex="-1" hidden>'
                      + "".join(shapes) + "</section>")
    if len(finals) != 1 or finals[0] == 0:
        raise ValueError("Пометь фигурой FINAL_SCREEN ровно один финальный слайд, отличный от стартового.")
    return px(size.attrib["cx"]), px(size.attrib["cy"]), finals[0], "".join(slides)


PAGE = """<!doctype html>
<html lang="ru"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>@@TITLE@@</title>
<style>
*{box-sizing:border-box}[hidden]{display:none!important}
body{margin:0;background:#f4f4f4;color:#292429;font:16px/1.35 Arial,sans-serif}
main{width:min(100%,@@W@@px);margin:auto}#frame{width:100%;position:relative;aspect-ratio:@@W@@/@@H@@;overflow:hidden}
#stage{position:absolute;top:0;left:0;width:@@W@@px;height:@@H@@px;transform-origin:top left}
.slide{position:absolute;inset:0}.slide:focus{outline:0}
.shape{box-sizing:border-box;position:absolute;display:flex;flex-direction:column;min-width:0;margin:0;
white-space:pre-wrap;overflow-wrap:break-word;line-height:1.12;color:#222;text-align:left;font:18px/1.12 Arial,sans-serif}
button.shape{appearance:none;cursor:pointer}button:focus-visible{outline:4px solid #005fcc;outline-offset:-4px}
.shape>img{display:block;width:100%;height:100%;object-fit:fill}
footer{max-width:70rem;margin:auto;padding:10px 14px;display:flex;gap:12px;align-items:center;flex-wrap:wrap}
footer button{font:inherit;padding:5px 12px}#notice{margin:0;flex:1;min-width:16rem}#notice.error{color:#9d1717}
</style></head><body><main><div id="frame"><div id="stage">@@SLIDES@@</div></div></main>
<footer><p id="notice" role="status" aria-live="polite"></p><button id="retry" hidden>Повторить запись</button>
<button id="finish" hidden>Завершить сеанс</button></footer>
<script>
'use strict';
const stage = document.querySelector('#stage'), slides = Array.from(stage.querySelectorAll('.slide'));
const notice = document.querySelector('#notice'), retry = document.querySelector('#retry'), finish = document.querySelector('#finish');
let page = 0, api, active = false, done = false, desired = null, remembered = '', closeRequested = false;
function report(message, error=false) {
  notice.textContent = message;
  notice.className = error ? 'error' : '';
}
function search(start) {
  let w = start;
  for (let i = 0; w && i < 64; i++) {
    try {
      if (w.API && typeof w.API.LMSInitialize === 'function') return w.API;
      if (w === w.parent) break;
      w = w.parent;
    } catch (e) { break; }
  }
  return null;
}
function discover() {
  let candidate = search(window);
  if (candidate) return candidate;
  try { candidate = search(window.opener); } catch (e) { /* Different origin */ }
  if (!candidate) { try { candidate = search(window.top.opener); } catch (e) { /* Different origin */ } }
  return candidate;
}
function invoke(method, ...params) {
  const result = String(api[method](...params));
  if ((method==='LMSGetValue' && String(api.LMSGetLastError())!=='0') ||
      (method!=='LMSGetValue' && result.toLowerCase()!=='true')) {
    const code = String(api.LMSGetLastError());
    throw new Error(method+' ('+code+') '+String(api.LMSGetErrorString(code) || ''));
  }
  return result;
}
function sync() {
  if (done) return;
  api = api || discover();
  if (!api) { report('Локальный просмотр. СДО не подключена, результат здесь не сохраняется.'); return; }
  try {
    if (!active) { invoke('LMSInitialize', ''); active=true; }
    if (!remembered) remembered = invoke('LMSGetValue', 'cmi.core.lesson_status') || 'not attempted';
    if (desired && remembered!=='completed' && remembered!=='passed' && desired!==remembered) {
      invoke('LMSSetValue','cmi.core.lesson_status',desired);
      invoke('LMSCommit','');
      remembered=desired;
    }
    if (closeRequested) {
      invoke('LMSCommit','');
      invoke('LMSFinish','');
      done=true; active=false;
      finish.hidden=true;
      report('Сеанс завершён. Можно закрыть урок.');
    } else {
      const complete = ['completed','passed'].includes(remembered);
      report(complete ? 'СДО подтвердила прохождение.' : 'В СДО сохранён статус «не пройден».');
      finish.hidden=!complete;
    }
    retry.hidden=true;
  } catch(e) {
    report('СДО не подтвердила сохранение. '+e.message,true);
    retry.hidden=false;
  }
}
function show(index, moveFocus=true) {
  slides[page].hidden = true;
  page=index;
  const slide=slides[page];
  for (const shape of slide.querySelectorAll('.shape')) shape.inert=false;
  for (const target of slide.querySelectorAll('[data-reveal-target]')) target.hidden=true;
  for (const button of slide.querySelectorAll('[data-reveal]')) button.setAttribute('aria-expanded','false');
  slide.hidden=false;
  if (moveFocus) slide.focus({preventScroll:true});
  if (page===@@FINAL@@) { desired='completed'; sync(); }
}
stage.addEventListener('click',event=>{
  const btn=event.target.closest('button');
  if (!btn || done) return;
  if (btn.hasAttribute('data-slide')) { show(Number(btn.dataset.slide)); return; }
  if (btn.dataset.reveal) {
    const targets=btn.dataset.reveal.split(" ").map(id=>document.getElementById(id));
    targets.forEach(el=>el.hidden=false);
    if(targets.length>1 && targets.some(el=>el.tagName==='BUTTON')){
      const scope = slides[page];
      for(const shape of scope.querySelectorAll('.shape')) shape.inert=!targets.includes(shape);
      targets.find(el=>el.tagName==='BUTTON').focus({preventScroll:true});
    }
    btn.setAttribute('aria-expanded','true');
  }
});
function scale() {
  stage.style.transform='scale('+(document.querySelector('#frame').clientWidth/@@W@@)+')';
}
window.addEventListener('resize',scale);
if ('ResizeObserver' in window) new ResizeObserver(scale).observe(document.querySelector('#frame'));
finish.addEventListener('click',()=>{closeRequested=true;sync();});
retry.addEventListener('click',sync);
window.addEventListener('pagehide',e=>{if (active && !done && !e.persisted) {closeRequested=true;sync();}});
scale(); show(0,false); desired='incomplete'; sync();
</script></body></html>"""


def manifest(title, token, resources=()):
    files = "".join(f'<file href="{escaped(path)}"/>' for path in resources)
    return f'''<?xml version="1.0" encoding="UTF-8"?>
<manifest identifier="PPT-{token}" version="1.0" xmlns="http://www.imsproject.org/xsd/imscp_rootv1p1p2"
 xmlns:adlcp="http://www.adlnet.org/xsd/adlcp_rootv1p2">
 <metadata><schema>ADL SCORM</schema><schemaversion>1.2</schemaversion></metadata>
 <organizations default="ORG"><organization identifier="ORG"><title>{escaped(title)}</title>
 <item identifier="ITEM" identifierref="RESOURCE"><title>{escaped(title)}</title></item>
 </organization></organizations>
 <resources><resource identifier="RESOURCE" type="webcontent" adlcp:scormtype="sco" href="index.html">
 <file href="index.html"/>{files}</resource></resources>
</manifest>'''


def publish(source, destination):
    if source.suffix.lower() != ".pptx" or destination.suffix.lower() != ".zip":
        raise ValueError("Укажи исходник с расширением .pptx и результат с расширением .zip.")
    with zipfile.ZipFile(source) as package:
        media = {}
        width, height, final, slides = read_presentation(package, media)
        title = source.stem
        if "docProps/core.xml" in package.namelist():
            title_node = xml_part(package,"docProps/core.xml").find("{http://purl.org/dc/elements/1.1/}title")
            if title_node is not None and title_node.text and title_node.text.strip():
                title = title_node.text.strip()
    # Insert rich content last so edited PowerPoint text is never interpreted as a template.
    page = (PAGE.replace("@@W@@",f"{width:g}").replace("@@H@@",f"{height:g}")
            .replace("@@FINAL@@",str(final)).replace("@@TITLE@@",escaped(title)).replace("@@SLIDES@@",slides))
    token = hashlib.sha256(page.encode("utf8")).hexdigest()[:16]
    destination.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=destination.parent, suffix=".tmp")
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp,"w",zipfile.ZIP_DEFLATED) as output:
            output.writestr("imsmanifest.xml", manifest(title, token, media))
            output.writestr("index.html", page)
            for filename, payload in media.items():
                output.writestr(filename, payload)
        os.replace(tmp,destination)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Упаковка учебного PowerPoint в SCORM 1.2")
    parser.add_argument("pptx", type=Path, help="сохранённая принятая версия презентации")
    parser.add_argument("zip", type=Path, help="выходной ZIP для СДО")
    args = parser.parse_args()
    try:
        publish(args.pptx, args.zip)
    except (OSError, zipfile.BadZipFile, ET.ParseError, KeyError, ValueError) as exc:
        sys.exit(f"Не удалось упаковать презентацию. {exc}")
    print(f"Готово: {args.zip}")
