"""Отрисовать макеты для согласования: python render_design.py design.json preview.html."""

import argparse
import base64
from html import escape
import json
from pathlib import Path
from design_model import make_states, read_design


PAGE = r"""<!doctype html>
<html lang="ru"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>__TITLE__</title>
<style>
*{box-sizing:border-box}[hidden]{display:none!important}
body{margin:0;padding:24px;background:#ece8e2;color:#29252a;font:16px/1.4 Arial,sans-serif}
main{max-width:1080px;margin:0 auto}header{display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:10px 18px;margin:0 0 16px}
h1{margin:0;font-size:clamp(17px,2.2vw,28px)}label{display:flex;gap:10px;align-items:center;font-size:14px}
select{max-width:65vw;padding:7px;border:1px solid #8c837e;border-radius:5px;color:inherit;background:white;font:inherit}
#frame{position:relative;width:100%;aspect-ratio:16/9;overflow:hidden;box-shadow:0 6px 24px #2c25271c}
#slide{position:absolute;inset:0 auto auto 0;width:960px;height:540px;transform-origin:top left;overflow:hidden;font-family:Arial,sans-serif}
.obj{position:absolute;display:flex;align-items:center;justify-content:center;white-space:pre-wrap;font-family:inherit;line-height:1.12;overflow:hidden;border:0}
.obj>span{display:block;width:100%}.obj img{width:100%;height:100%;display:block}
button.obj{cursor:pointer}button.obj:focus-visible{outline:4px solid #1568a0;outline-offset:-4px}
@media(max-width:650px){body{padding:10px}label{font-size:13px}header{gap:5px}h1{font-size:17px}}
</style>
<main><header><h1>__TITLE__</h1><label>Показать макет <select id="gallery" aria-label="Показать макет"></select></label></header>
<div id="frame"><div id="slide" role="region" aria-label="Экран упражнения"></div></div></main>
<script id="payload" type="application/json">__DATA__</script>
<script>
const {states,images,gallery} = JSON.parse(document.getElementById('payload').textContent);
const select=document.getElementById('gallery'), board=document.getElementById('slide'), frame=document.getElementById('frame');
const keyFor=(key,open)=>JSON.stringify([key,open || false]);
const manualValue='current';
const currentOption=new Option('Текущий экран',manualValue);
currentOption.hidden=true; select.add(currentOption);
gallery.forEach(row=>select.add(new Option(row.label,keyFor(row.key,row.open))));
function render(key,open=false){
 const state=states[key], nodes=new Map();
 const hidden=new Set(state.objects.flatMap(o=>o.targets || []));
 const source = state.objects.find(o=>o.id===open) || (open===true && state.objects.find(o=>o.reveal));
 const visible = new Set(source ? source.targets : []);
 const modal = source && source.targets.length>1 && state.objects.some(o=>visible.has(o.id)&&o.link);
 let chosen=keyFor(key,open);
 if(source && ![...select.options].some(opt=>opt.value===chosen) && state.objects.filter(o=>o.reveal).length===1)
   chosen=keyFor(key,true);
 select.value=[...select.options].some(opt=>opt.value===chosen)?chosen:manualValue;
 board.replaceChildren();board.style.background=state.background;board.setAttribute('aria-label',state.name);
 for(const obj of state.objects){
   const active=!!(obj.link||obj.reveal);
   const elem=document.createElement(active?'button':'div');
   if(active)elem.type='button';
   elem.className='obj';elem.dataset.object=obj.id;
   Object.assign(elem.style,{left:obj.x+'px',top:obj.y+'px',width:obj.w+'px',height:obj.h+'px'});
   if(obj.type==='image'){
     const img=new Image();img.src=images[obj.src];img.alt=obj.alt;elem.append(img);
   }else{
     const rgba = obj.fill+Math.round(255*(obj.opacity ?? 1)).toString(16).padStart(2,"0");
     Object.assign(elem.style,{fontFamily:obj.font || "Arial",fontSize:obj.size+'px',fontWeight:obj.bold?'700':'400',textAlign:obj.align,color:obj.ink,
       background:rgba,borderRadius:obj.radius==='round'?Math.min(obj.h*.167,obj.w*.167)+'px':'0',padding:'0 '+obj.pad+'px'});
     const text=document.createElement('span');text.textContent=obj.text;elem.append(text);
     if(!obj.text)elem.setAttribute('aria-hidden','true');
   }
   nodes.set(obj.id,elem);
   if(hidden.has(obj.id)&&!visible.has(obj.id))elem.hidden=true;
   elem.inert=!!modal&&!visible.has(obj.id);
   if(obj.reveal){
     elem.setAttribute('aria-expanded',String(source===obj));
     elem.onclick=()=>render(key,obj.id);
   }
   if(obj.link)elem.onclick=()=>render(obj.link);
   board.append(elem);
 }
 if(modal) [...visible].map(id=>nodes.get(id)).find(el=>el.tagName==='BUTTON')?.focus({preventScroll:true});
}
select.onchange=()=>{if(select.value!==manualValue)render(...JSON.parse(select.value))};
function resize(){board.style.transform='scale('+frame.clientWidth/960+')'}
new ResizeObserver(resize).observe(frame);render(gallery[0].key);resize();
</script></html>"""


def gallery(data, states):
    if data["mode"] == "explore" and data.get("feedback_mode") == "overlay":
        rule_button = next(obj["id"] for obj in states["start"]["objects"] if obj["reveal"])
        rows=[{"label":"Вступление","key":"start","open":False},
              {"label":"Открытое правило","key":"start","open":rule_button},
              {"label":"Письмо до выбора","key":"task_0","open":False}]
        for obj in states["task_0"]["objects"]:
            if obj.get("action","").startswith("clue:"):
                rows.append({"label":"Пояснение — "+obj["text"],"key":"task_0","open":obj["id"]})
        full=(1<<len(data["clues"]))-1
        rows.extend([{"label":"Все детали просмотрены","key":f"task_{full}","open":False},
                     {"label":"Разбор завершён","key":"finish","open":False}])
        return rows
    if data["mode"]=="screens":
        keys = list(states)
    else:
        count = len(data["clues"])
        keys = ["start","task_0"] + [f"detail_{1<<i}_{i}" for i in range(count)] + [f"task_{(1<<count)-1}","finish"]
    rows = []
    for key in keys:
        state = states[key]
        rows.append({"label":state["name"],"key":key,"open":False})
        if any(obj["reveal"] for obj in state["objects"]):
            rows.append({"label":state["name"]+" — после нажатия","key":key,"open":True})
    return rows


def render(design_path, output):
    data=read_design(design_path)
    states=make_states(data)
    images={}
    for state in states.values():
        for obj in state["objects"]:
            if obj["type"]=="image" and obj["src"] not in images:
                path=data["_root"]/obj["src"]
                mime="image/png" if path.suffix.lower()==".png" else "image/jpeg"
                content=base64.b64encode(path.read_bytes()).decode("ascii")
                images[obj["src"]]=f"data:{mime};base64,{content}"
    payload=json.dumps({"states":states,"images":images,"gallery":gallery(data,states)},
                       ensure_ascii=False,separators=(",",":")).replace("<",r"\u003c")
    page=PAGE.replace("__TITLE__",escape(data["title"])).replace("__DATA__",payload)
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(page,encoding="utf-8")


if __name__ == "__main__":
    parser=argparse.ArgumentParser(description="Отрисовать автономный HTML с принятыми макетами")
    parser.add_argument("design",type=Path)
    parser.add_argument("output",type=Path)
    args=parser.parse_args()
    if args.output.suffix.lower() not in (".html",".htm"):
        parser.error("Укажи имя выходного файла с расширением .html")
    try:
        render(args.design,args.output)
    except (OSError,ValueError,KeyError) as error:
        parser.exit(1,f"Ошибка макета: {error}\n")
    print(args.output.resolve())
