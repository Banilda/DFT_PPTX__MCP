from __future__ import annotations

import shutil
from pathlib import Path

from .adaptive_experiment import BLUE, GRAY, TEXT, _clear_content, _set_font
from .component_catalog import _label, _rect
from .powerpoint import powerpoint_app


def _slide(presentation, seed: Path, title: str):
    presentation.Slides.InsertFromFile(str(seed), presentation.Slides.Count)
    slide = presentation.Slides(presentation.Slides.Count); _clear_content(slide)
    shape = slide.Shapes(1); shape.TextFrame2.TextRange.Text = title
    _set_font(shape.TextFrame2.TextRange.Font, size=28)
    return slide


def _bar(slide, x, y, w, label, value, maximum=100, highlight=False):
    _label(slide, x, y, 160, 22, label, 11, medium := False)
    _rect(slide, x + 170, y + 3, w - 230, 16, color=0xE3E1DF, radius=False)
    _rect(slide, x + 170, y + 3, (w - 230) * value / maximum, 16, color=BLUE if highlight else 0xB6B3B0, radius=False)
    _label(slide, x + w - 54, y, 54, 22, f"{value}%", 11, highlight)


def _stack(slide, x, y, w, label, values):
    _label(slide, x, y, 150, 22, label, 10)
    colors = [BLUE, 0xD3A76A, 0xC7C4C1, 0xE3E1DF]
    xx = x + 160
    for i, value in enumerate(values):
        width = (w - 160) * value / 100
        _rect(slide, xx, y + 3, width, 16, color=colors[i], radius=False); xx += width


def build_consulting_gallery(seed: Path, output_dir: Path):
    seed, output_dir = seed.resolve(), output_dir.resolve(); output_dir.mkdir(parents=True, exist_ok=True)
    previews = output_dir / "previews"; previews.mkdir(exist_ok=True)
    output = output_dir / "consulting-components.pptx"; shutil.copy2(seed, output)
    with powerpoint_app() as app:
        p = app.Presentations.Open(str(output), ReadOnly=False, Untitled=False, WithWindow=False)
        try:
            s = p.Slides(1); _clear_content(s); s.Shapes(1).TextFrame2.TextRange.Text = "Insight + exhibit + implication"; _set_font(s.Shapes(1).TextFrame2.TextRange.Font, size=28)
            _label(s, 48, 160, 360, 70, "Инвесторы ожидают сочетания устойчивости и инноваций", 22, True, BLUE)
            _label(s, 48, 250, 360, 98, "Доказательство формулируется рядом с exhibit, а не отдельным абзацем внизу слайда.", 13)
            _rect(s, 444, 150, 468, 230); [_bar(s, 464, 180 + i*40, 428, l, v, 100, i==0) for i,(l,v) in enumerate((("Киберриски",55),("Волатильность",44),("Технологии",42),("Геополитика",25)))]
            _label(s, 444, 402, 468, 42, "Implication: инвестиции должны одновременно снижать риск и создавать новые возможности.", 12, True)

            s = _slide(p, seed, "Ranked bars и survey distribution")
            _label(s, 48, 150, 410, 28, "Рейтинг приоритетов", 18, True)
            for i,(l,v) in enumerate((("Инновации",47),("AI-инвестиции",42),("Конкурентность",37),("Устойчивость",29))): _bar(s,48,194+i*44,410,l,v,50,i==0)
            _label(s, 500, 150, 412, 28, "Распределение ответов", 18, True)
            for i,(l,v) in enumerate((("Трансформация",[48,29,18,5]),("Кибербезопасность",[45,31,22,2]),("Гибкость модели",[39,32,24,5]))): _stack(s,500,200+i*56,412,l,v)
            _label(s, 660, 380, 252, 28, "Согласен · нейтрально · не согласен", 9)

            s = _slide(p, seed, "Waterfall и сценарный диапазон")
            _label(s, 48, 150, 420, 28, "Мост от текущего состояния к цели", 18, True)
            vals=[("2024",42,BLUE),("Эффект A",18,0x8BC9DF),("Эффект B",-9,0xD3A76A),("Эффект C",24,0x8BC9DF),("2027",75,BLUE)]
            base=410
            for i,(l,v,c) in enumerate(vals):
                h=abs(v)*2.5; y=base-h if v>=0 else base-105
                _rect(s,70+i*74,y,52,h,color=c,radius=False); _label(s,62+i*74,420,68,22,l,9)
            _label(s, 520, 150, 392, 28, "Три сценария", 18, True)
            for i,(name,value,desc) in enumerate((("Низкий",58,"ограниченное внедрение"),("Базовый",75,"текущая траектория"),("Высокий",94,"ускоренная трансформация"))):
                y=204+i*82; _label(s,520,y,100,24,name,12,True); _label(s,632,y-8,118,42,str(value),30,True,BLUE); _label(s,750,y,162,32,desc,10)

            s = _slide(p, seed, "Small multiples и heatmap")
            _label(s,48,150,420,28,"Одинаковая шкала для сравнения сегментов",18,True)
            for panel in range(3):
                x=48+panel*145; _rect(s,x,196,130,170); _label(s,x+10,208,110,22,f"Сегмент {panel+1}",11,True)
                for i,v in enumerate(([35,62,48],[52,58,74],[29,44,81])[panel]): _rect(s,x+18+i*34,338-v,22,v,color=BLUE,radius=False)
            _label(s,520,150,392,28,"Интенсивность по двум измерениям",18,True)
            matrix=[[.2,.5,.8,.3],[.7,.9,.4,.2],[.3,.6,.7,.9],[.1,.4,.5,.8]]
            for r,row in enumerate(matrix):
                for c,v in enumerate(row): _rect(s,560+c*72,208+r*54,62,44,color=int(0xEFEDEC-(int(v*60)<<16)-(int(v*20)<<8)),radius=False)

            s = _slide(p, seed, "Executive summary и action agenda")
            for i,(h,e) in enumerate((("01  Рынок ускоряется","Ключевые показатели растут быстрее базового сценария."),("02  Риски концентрируются","Технологии и киберриски требуют единого ответа."),("03  Нужны решения","Следующий шаг должен иметь владельца и срок."))):
                y=150+i*86; _label(s,48,y,380,28,h,16,True,BLUE); _label(s,48,y+34,380,36,e,11)
            _rect(s,480,150,432,286); _label(s,502,170,388,28,"Action agenda",18,True)
            for i,(a,o,t) in enumerate((("Запустить пилот","Продукт","Q1"),("Проверить риски","Риск","Q1"),("Масштабировать","Бизнес","Q2"))):
                y=222+i*62; _label(s,502,y,210,24,a,12,True); _label(s,720,y,96,24,o,10); _label(s,832,y,58,24,t,10,True,BLUE)

            p.Save()
            for i in range(1,6): p.Slides(i).Export(str(previews/f"slide-{i:02d}.png"),"PNG")
        finally: p.Close()
    return output
