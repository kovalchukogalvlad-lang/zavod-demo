"""Read a designer's slide layouts and expand an interaction into linked states."""

import json
import math
from pathlib import Path
import re
from string import Formatter
from copy import deepcopy


WIDTH, HEIGHT = 960, 540
SCREEN_KEYS = ("start", "task", "feedback", "final")


def check(condition, message):
    if not condition:
        raise ValueError(message)


def read_design(path):
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    check(data.get("version") == 1, "Нужен design.json версии 1")
    check(isinstance(data.get("title"), str) and data["title"].strip(), "Заполни title")
    check(isinstance(data.get("palette"), dict), "Заполни palette")
    for name, value in data["palette"].items():
        check(isinstance(value,str) and re.fullmatch(r"#[0-9a-fA-F]{6}", value), f"Цвет {name}: нужен #RRGGBB")
    mode = data.get("mode","explore")
    check(mode in ("explore","screens"), "mode должен быть explore или screens")
    data["mode"] = mode
    check(isinstance(data.get("screens"), dict) and data["screens"], "Заполни screens")
    direct = mode == "screens"
    clues = [] if direct else data.get("clues")
    if not direct:
        check(isinstance(clues,list) and 2 <= len(clues) <= 4, "В режиме explore от 2 до 4 элементов clues")
    else:
        check(data.get("start") in data["screens"] and data.get("final") in data["screens"] and data["start"] != data["final"],
              "Укажи разные существующие экраны start и final")
    final_id = data["final"] if direct else "final"
    clue_ids = []
    for clue in clues:
        for key in ("id","title","quote","explanation"):
            check(isinstance(clue.get(key), str) and clue[key].strip(), f"Заполни {key} у каждого элемента clues")
        clue_ids.append(clue["id"])
    check(len(set(clue_ids)) == len(clue_ids), "Каждому элементу clues нужен уникальный id")
    data["_root"] = path.parent.resolve()
    for stage in (data["screens"] if direct else SCREEN_KEYS):
        screen = data.get("screens",{}).get(stage,{})
        objects = screen.get("objects")
        check(screen.get("name") and isinstance(objects,list) and objects, f"Добавь screens.{stage}.name и objects")
        ids = [obj.get("id") for obj in objects]
        check(all(isinstance(i,str) and i for i in ids) and len(set(ids)) == len(ids), f"Проверь ID объектов на экране {stage}")
        actions = [item["action"] for item in objects if item.get("action")]
        reveal = [a for a in actions if a.startswith("show:")]
        if direct:
            check(len(reveal)<=1, f"На экране {stage} поддерживается один триггер появления")
            check(all(a.startswith("go:") and a[3:] in data["screens"] for a in actions if a not in reveal),f"Проверь адреса переходов go: на экране {stage}")
        else:
            needed = {"start":["start"],"task":["finish"]+["clue:"+i for i in clue_ids],"feedback":["back"],"final":[]}[stage]
            if stage == "start" and data.get("feedback_mode") == "overlay":
                needed.append("start")
            check(sorted(a for a in actions if a not in reveal) == sorted(needed), f"Проверь переходы экрана {stage}. Нужны {needed}")
        if (stage == "start" and not direct) or reveal:
            check(len(reveal) == 1 and reveal[0][5:] in ids, "На start нужна кнопка с action show:ID существующего объекта")
            target = next(obj for obj in objects if obj["id"] == reveal[0][5:])
            check(not target.get("action"), "Показываемый по нажатию объект должен быть отдельным пояснением")
        if stage == final_id:
            check(any(o["id"]=="FINAL_SCREEN" and o.get("type")=="text" and o.get("text") for o in objects),
                  "Заголовок финала должен иметь id FINAL_SCREEN")
        else:
            check("FINAL_SCREEN" not in ids, "Метка FINAL_SCREEN должна быть только на итоговом экране")
    if direct:
        graph = {s:{o["action"][3:] for o in v["objects"] if o.get("action","").startswith("go:")} for s,v in data["screens"].items()}
        def reachable(start, nodes):
            seen = set()
            todo = [start]
            while todo:
                key = todo.pop()
                if key not in seen:
                    seen.add(key)
                    todo.extend(nodes[key] - seen)
            return seen
        check(len(reachable(data["start"],graph))==len(graph),"В макете есть экраны, до которых нельзя дойти со старта")
        reverse = {s:{origin for origin,dests in graph.items() if s in dests} for s in graph}
        check(len(reachable(data["final"],reverse))==len(graph),"На одном из экранов нет пути к финалу")
    return data


def color(data, value):
    result = data["palette"].get(value, value)
    check(isinstance(result,str) and re.fullmatch(r"#[0-9a-fA-F]{6}",result), f"Цвет не найден в palette: {value}")
    return result.upper()


def local_picture(data, source):
    path = (data["_root"] / source).resolve()
    check(data["_root"] in path.parents, f"Картинка должна находиться в папке дизайна: {source}")
    check(path.is_file() and path.suffix.lower() in (".png",".jpg",".jpeg"), f"Нужна локальная PNG/JPEG: {source}")
    with path.open("rb") as image:
        signature = image.read(8)
    expected = b"\x89PNG\r\n\x1a\n" if path.suffix.lower()==".png" else b"\xff\xd8"
    check(signature.startswith(expected), f"Содержимое не совпадает с форматом картинки: {source}")
    return path


def substitute(template, fields):
    try:
        for _, key, spec, conversion in Formatter().parse(template):
            if key is not None:
                check(key in fields and not spec and not conversion, f"Неизвестное поле макета: {{{key}}}")
        return template.format_map(fields)
    except (ValueError, KeyError) as error:
        raise ValueError(f"Проверь текст {template!r}: {error}") from error


def make_states(data):
    clues = data.get("clues",[]) if data["mode"]=="explore" else []
    indices = {clue["id"]:index for index,clue in enumerate(clues)}
    full = (1 << len(clues)) - 1
    states = {}

    def add(key, stage, mask=0, detail=None):
        layout = data["screens"][stage]
        background = color(data,layout["background"])
        objects = []
        fields = {"course":data["title"], "found":bin(mask).count("1"), "total":len(clues)}
        if detail is not None:
            fields.update(clues[detail])
        for original in layout["objects"]:
            action = original.get("action","")
            if action=="finish" and mask!=full:
                continue
            obj = dict(original)
            typ = obj["type"]
            check(typ in ("text","rect","button","image"), f"Неизвестный тип {typ}")
            x,y,w,h = [obj.get(axis) for axis in ("x","y","w","h")]
            check(all(isinstance(v,(int,float)) and math.isfinite(v) for v in (x,y,w,h)), f"Укажи x, y, w, h для {obj['id']}")
            check(x>=0 and y>=0 and w>0 and h>0 and x+w<=WIDTH and y+h<=HEIGHT,f"Объект {obj['id']} за границами экрана")
            values = dict(fields)
            link = ""
            if action.startswith("clue:"):
                idx = indices[action[5:]]
                values.update(clues[idx])
                visited = bool(mask & (1 << idx))
                if visited:
                    for field in ("text","fill","ink"):
                        if "checked_"+field in obj:
                            obj[field] = obj["checked_"+field]
                link = f"detail_{mask | (1 << idx)}_{idx}"
            elif action == "start":
                link = "task_0"
            elif action == "back":
                link = f"task_{mask}"
            elif action == "finish":
                link = "finish"
            elif action.startswith("go:"):
                link = action[3:]
            if action:
                check(typ=="button",f"Добавь action к кнопке, а не к {obj['id']}")
            obj["link"] = link
            obj["reveal"] = action[5:] if action.startswith("show:") else ""
            obj["targets"] = ([obj["reveal"]] + obj.get("also_show",[])) if obj["reveal"] else []
            if typ == "image":
                src = substitute(obj["src"],values)
                obj["src"] = str(local_picture(data,src).relative_to(data["_root"]).as_posix())
                obj["alt"] = substitute(obj.get("alt",""),values)
            else:
                obj["text"] = substitute(obj.get("text",""),values)
                obj["fill"] = color(data,obj.get("fill",background))
                obj["opacity"] = obj.get("opacity",1)
                check(isinstance(obj["opacity"],(int,float)) and 0<=obj["opacity"]<=1,"opacity: число от 0 до 1")
                obj["font"] = obj.get("font","Arial")
                check(isinstance(obj["font"],str) and re.fullmatch(r"[\w .-]+",obj["font"]),"Недопустимое имя шрифта")
                obj["ink"] = color(data,obj.get("ink",data.get("default_ink","#222222")))
                obj["size"] = obj.get("size",20)
                obj["pad"] = obj.get("pad",0)
                obj["bold"] = bool(obj.get("bold",False))
                obj["align"] = obj.get("align","center" if typ=="button" else "left")
                obj["radius"] = obj.get("radius","round" if typ=="button" else "square")
                check(obj["radius"] in ("round","square") and obj["align"] in ("left","center","right"),f"Проверь форму и выравнивание {obj['id']}")
                check(isinstance(obj["size"],(int,float)) and 1<=obj["size"]<=180 and isinstance(obj["pad"],(int,float)) and 0<=obj["pad"]<w/2, f"Проверь размер шрифта и поля {obj['id']}")
            objects.append(obj)
        states[key] = {"name":substitute(layout["name"],fields), "background":background, "objects":objects, "stage":stage}

    if data["mode"] == "screens":
        for stage in [data["start"]] + [s for s in data["screens"] if s != data["start"]]:
            add(stage,stage)
        return states
    add("start","start")
    for mask in range(full+1):
        add(f"task_{mask}","task",mask)
    for mask in range(1,full+1):
        for idx in range(len(clues)):
            if mask & (1 << idx):
                add(f"detail_{mask}_{idx}","feedback",mask,idx)
    add("finish","final")
    if data.get("feedback_mode") == "overlay":
        # Two equivalent task states let returning to an already inspected clue
        # reset PowerPoint's entrance animations without a self-hyperlink.
        expanded = {}
        expanded["start"] = states["start"]
        for mask in range(full+1):
            for twin in ((False,True) if mask else (False,)):
                suffix = "_copy" if twin else ""
                state = deepcopy(states[f"task_{mask}"])
                controls = list(state["objects"])
                for button in controls:
                    action = button.get("action","")
                    if not action.startswith("clue:"):
                        continue
                    idx = indices[action[5:]]
                    after = mask | (1<<idx)
                    feedback = deepcopy(states[button["link"]]["objects"])
                    button["link"] = ""
                    prefix = button["id"] + "_"
                    for obj in feedback:
                        obj["id"] = prefix + obj["id"]
                        if obj.get("action") == "back":
                            obj["link"] = f"task_{after}" + ("" if twin or mask!=after else "_copy")
                    button["targets"] = [obj["id"] for obj in feedback]
                    button["reveal"] = button["targets"][0]
                    state["objects"].extend(feedback)
                expanded[f"task_{mask}{suffix}"] = state
        expanded["finish"] = states["finish"]
        return expanded
    return states
