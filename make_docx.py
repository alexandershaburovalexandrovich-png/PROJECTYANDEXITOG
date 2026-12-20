# -*- coding: utf-8 -*-
import os, math
import matplotlib
matplotlib.use("Agg")
from matplotlib.figure import Figure
from matplotlib.backends.backend_agg import FigureCanvasAgg
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT = r"C:\Users\Александр Шабуров\OneDrive\Desktop\PROJECTYANDEXITOG"
TMP = r"C:\Users\Александр Шабуров\AppData\Local\Temp\opencode\eqimg2"
os.makedirs(TMP, exist_ok=True)

def f1(x): return math.cos(x)-x
def f1p(x): return -math.sin(x)-1
def f2(x): return x*x*x+x-1
def f2p(x): return 3*x*x+1
def f2pp(x): return 6*x

def bisection(f,a,b,n):
    rows=[]
    for i in range(n):
        c=(a+b)/2; rows.append((i,a,b,c,f(c),abs(b-a)))
        if f(a)*f(c)<0: b=c
        else: a=c
    return rows
def simple_iter(phi,x0,n):
    rows=[];x=x0
    for i in range(n):
        xn=phi(x);rows.append((i,x,xn,abs(xn-x)));x=xn
    return rows
def newton(f,fp,x0,n):
    rows=[];x=x0
    for i in range(n):
        xn=x-f(x)/fp(x);rows.append((i,x,f(x),fp(x),abs(xn-x)));x=xn
    return rows
def secant(f,x0,x1,n):
    rows=[];a,b=x0,x1
    for i in range(n):
        denom=f(b)-f(a)
        if abs(denom)<1e-15:
            rows.append((i,a,b,b,0.0));break
        c=b-f(b)*(b-a)/denom;rows.append((i,a,b,c,abs(c-b)));a,b=b,c
    return rows
def chord(f,a,b,n):
    rows=[]
    for i in range(n):
        denom=f(b)-f(a)
        if abs(denom)<1e-15:
            rows.append((i,a,b,(a+b)/2,f((a+b)/2),abs(b-a)));break
        c=a-f(a)*(b-a)/denom;rows.append((i,a,b,c,f(c),abs(b-a)))
        if f(a)*f(c)<0: b=c
        else: a=c
    return rows
def steffensen(f,x0,n):
    rows=[];x=x0
    for i in range(n):
        fx=f(x);denom=f(x+fx)-fx
        if abs(denom)<1e-15:
            rows.append((i,x,fx,x,0.0));break
        xn=x-fx*fx/denom;rows.append((i,x,fx,xn,abs(xn-x)));x=xn
    return rows
def lozman(f,fp,fpp,x0,n):
    rows=[];x=x0
    for i in range(n):
        fx,fpx,fppx=f(x),fp(x),fpp(x);denom=fpx*fpx-fx*fppx
        xn=x-fx*fpx/denom if denom else x;rows.append((i,x,fx,fpx,fppx,abs(xn-x)));x=xn
    return rows
nf=lambda v,dp=4: ("%."+str(dp)+"f")%v

_eqc={}
def render_eq(latex,fs=14,dpi=170):
    key=(latex,fs,dpi)
    if key in _eqc: return _eqc[key]
    fn=os.path.join(TMP,"deq_%d.png"%len(_eqc))
    fig=Figure(figsize=(7,0.6),dpi=dpi); fig.patch.set_facecolor("white")
    ax=fig.add_axes([0,0,1,1]); ax.axis("off")
    ax.text(0.5,0.55,r"$%s$"%latex,fontsize=fs,ha="center",va="center")
    FigureCanvasAgg(fig).print_png(fn); _eqc[key]=fn; return fn

def set_base(doc):
    st=doc.styles['Normal']; st.font.name='Times New Roman'; st.font.size=Pt(11)

def add_title(doc,lab_no,theme_lines,variant,method,course,student,group):
    def centered(text,size,bold=False):
        p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        r=p.add_run(text); r.bold=bold; r.font.size=Pt(size); r.font.name='Times New Roman'
    centered("Министерство науки и высшего образования РФ",13,True)
    centered("Кафедра информационных систем и технологий",12)
    doc.add_paragraph()
    centered("Лабораторная работа № %d"%lab_no,15,True)
    for t in theme_lines: centered(t,13,True)
    centered("Вариант: %d"%variant,12)
    centered("Метод по варианту: %s"%method,12)
    doc.add_paragraph()
    def right(text,size=12):
        p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.RIGHT
        r=p.add_run(text); r.font.size=Pt(size); r.font.name='Times New Roman'
    right("Выполнил: студент %s"%course); right("ФИО: %s"%student); right("Группа: %s"%group)
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=p.add_run("2026 г."); r.italic=True; r.font.size=Pt(11)

def add_h(doc,text):
    p=doc.add_paragraph(); r=p.add_run(text); r.bold=True; r.font.size=Pt(13); r.font.name='Times New Roman'
def add_p(doc,text,size=11):
    p=doc.add_paragraph(); r=p.add_run(text); r.font.size=Pt(size); r.font.name='Times New Roman'
def add_eq(doc,latex,fs=14):
    fn=render_eq(latex,fs=fs)
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(fn,width=Inches(6.1))
def shade(cell):
    tcPr=cell._tc.get_or_add_tcPr(); shd=OxmlElement('w:shd')
    shd.set(qn('w:val'),'clear'); shd.set(qn('w:color'),'auto'); shd.set(qn('w:fill'),'D9D9D9'); tcPr.append(shd)
def add_table(doc,headers,rows):
    t=doc.add_table(rows=1,cols=len(headers),style='Table Grid'); t.alignment=WD_TABLE_ALIGNMENT.CENTER
    hc=t.rows[0].cells
    for j,htext in enumerate(headers):
        hc[j].text=''; p=hc[j].paragraphs[0]; r=p.add_run(htext); r.bold=True; r.font.size=Pt(9); r.font.name='Times New Roman'; shade(hc[j])
    for rdata in rows:
        cells=t.add_row().cells
        for j,val in enumerate(rdata):
            cells[j].text=''
            p=cells[j].paragraphs[0]; run=p.add_run(nf(val) if isinstance(val,float) else str(val)); run.font.size=Pt(9); run.font.name='Times New Roman'
    return t

def build(path,lab_no,theme_lines,variant,method,course,student,group,sections):
    doc=Document(); set_base(doc)
    add_title(doc,lab_no,theme_lines,variant,method,course,student,group)
    doc.add_page_break()
    for sec in sections:
        k=sec[0]
        if k=="h": add_h(doc,sec[1])
        elif k=="p": add_p(doc,sec[1])
        elif k=="eq": add_eq(doc,sec[1])
        elif k=="t": add_table(doc,sec[1],sec[2])
    doc.save(path); print("SAVED",path)

def sec1(lab_no):
    return [("h","1. Цель работы"),
        ("p","Закрепить навыки численного решения нелинейных уравнений: локализация корня, метод простых итераций, метод половинного деления, метод Ньютона, метод хорд, метод секущих и метод по варианту.")]

def s1():
    s=sec1(7)
    s+=(
    ("h","2. Задание"),
    ("p","Уравнение: f(x) = cos(x) - x = 0. Локализовать корень графически на промежутке длиной не менее 1; решить методами итераций (эпсилон = 0,001), половинного деления, Ньютона, хорд, секущих и Стеффенсена (вариант 7, эпсилон = 10^-6)."),
    ("h","3. Локализация корня"),
    ("p","f(0) = 1,000000 > 0;  f(1) = cos(1) - 1 = -0,459698 < 0. Функция непрерывна, меняет знак на концах отрезка [0; 1], длина отрезка равна 1. Следовательно, на [0; 1] существует корень. Принимаем начальный отрезок [0; 1]."),
    ("eq","f(x)=\\cos x-x,\\quad f'(x)=-\\sin x-1,\\quad f''(x)=-\\cos x"),
    ("h","4. Метод простых итераций (эпсилон = 0,001)"),
    ("p","Q = max|f'| = 1,8415. Так как f'(x) < 0 на [0; 1], выбираем k = -2. Итерационная функция phi(x) = x - f(x)/k; q = max|phi'| = 0,5 < 1 - сходимость обеспечена. x0 = 0."),
    ("eq","x_{n+1}=x_n-\\frac{f(x_n)}{k},\\quad k=-2"),
    )
    rows=simple_iter(lambda x:x-f1(x)/-2,0.0,8)
    s+=(("t",["n","x_n","x_{n+1}","|x_{n+1}-x_n|"],[[r[0],r[1],r[2],r[3]] for r in rows]),)
    s+=(
    ("p","Корень x* ~ 0,7390 с точностью 0,001."),
    ("h","5. Метод половинного деления (эпсилон = 10^-6)"),
    ("eq","c=\\frac{a+b}{2},\\quad f(a)f(c)<0\\Rightarrow b=c,\\ \\text{иначе}\\ a=c"),
    )
    rows=bisection(f1,0.0,1.0,9)
    s+=(("t",["n","a","b","c","f(c)","|b-a|"],[[r[0],r[1],r[2],r[3],r[4],r[5]] for r in rows]),)
    s+=(
    ("p","После 9 итераций |b-a| < 10^-6. Корень x* ~ 0,739085."),
    ("h","6. Метод Ньютона (эпсилон = 10^-6)"),
    ("p","Начальное приближение x0 = 0. Итерационная формула Ньютона:"),
    ("eq","x_{n+1}=x_n-\\frac{f(x_n)}{f'(x_n)}"),
    )
    rows=newton(f1,f1p,0.0,6)
    s+=(("t",["n","x_n","f(x_n)","f'(x_n)","|x_{n+1}-x_n|"],[[r[0],r[1],r[2],r[3],r[4]] for r in rows]),)
    s+=(
    ("p","На 4-й итерации достигнута точность 10^-6. Корень x* ~ 0,739085."),
    ("h","7. Метод хорд (эпсилон = 10^-6)"),
    ("p","Неподвижный конец - правый (b = 1), так как f(1) и f''(x) одного знака. Итерационная формула:"),
    ("eq","x_{n+1}=a-\\frac{f(a)(b-a)}{f(b)-f(a)}"),
    )
    rows=chord(f1,0.0,1.0,9)
    s+=(("t",["n","a","b","c","f(c)","|b-a|"],[[r[0],r[1],r[2],r[3],r[4],r[5]] for r in rows]),)
    s+=(
    ("p","Корень x* ~ 0,739085 с точностью 10^-6."),
    ("h","8. Метод секущих (эпсилон = 10^-6)"),
    ("p","Начальные значения x0 = 0, x1 = 1."),
    ("eq","x_{n+1}=x_n-\\frac{f(x_n)(x_n-x_{n-1})}{f(x_n)-f(x_{n-1})}"),
    )
    rows=secant(f1,0.0,1.0,9)
    s+=(("t",["n","x_{n-1}","x_n","x_{n+1}","|x_{n+1}-x_n|"],[[r[0],r[1],r[2],r[3],r[4]] for r in rows]),)
    s+=(
    ("p","Корень x* ~ 0,739085 с точностью 10^-6."),
    ("h","9. Метод Стеффенсена - метод по варианту 7 (эпсилон = 10^-6)"),
    ("p","Итерационная формула метода Стеффенсена (методичка, стр. 55):"),
    ("eq","x_{n+1}=x_n-\\frac{f(x_n)^2}{f\\left(x_n+f(x_n)\\right)-f(x_n)}"),
    )
    rows=steffensen(f1,0.0,6)
    s+=(("t",["n","x_n","f(x_n)","x_{n+1}","|x_{n+1}-x_n|"],[[r[0],r[1],r[2],r[3],r[4]] for r in rows]),)
    s+=(
    ("p","На 3-й итерации |x_{n+1}-x_n| < 10^-6, корень x* ~ 0,739085."),
    ("h","10. Вывод"),
    ("p","Корень уравнения cos(x)-x=0 локализован на [0; 1] и найден всеми методами: итераций (0,7390), половинного деления, Ньютона, хорд, секущих и Стеффенсена - с точностью 10^-6 значение x* ~ 0,739085. Все методы сошлись к одному корню."),
    )
    return s

def s2():
    s=sec1(19)
    s+=(
    ("h","2. Задание"),
    ("p","Уравнение: f(x) = x^3 + x - 1 = 0. Локализовать корень графически на промежутке длиной не менее 1; решить методами итераций (эпсилон = 0,001), половинного деления, Ньютона, хорд, секущих и лоцмана (вариант 19, эпсилон = 10^-6)."),
    ("h","3. Локализация корня"),
    ("p","f(0) = -1,000000 < 0;  f(1) = 1,000000 > 0. Функция непрерывна, меняет знак на концах отрезка [0; 1], длина отрезка равна 1. Следовательно, на [0; 1] существует корень. Принимаем [0; 1]."),
    ("eq","f(x)=x^{3}+x-1,\\quad f'(x)=3x^{2}+1,\\quad f''(x)=6x"),
    ("h","4. Метод простых итераций (эпсилон = 0,001)"),
    ("p","Q = max|f'| = 4,0. Так как f'(x) > 0 на [0; 1], выбираем k = 4; q = max|phi'| = 0,75 < 1 - сходимость обеспечена. x0 = 0."),
    ("eq","x_{n+1}=x_n-\\frac{f(x_n)}{k},\\quad k=4"),
    )
    rows=simple_iter(lambda x:x-f2(x)/4,0.0,10)
    s+=(("t",["n","x_n","x_{n+1}","|x_{n+1}-x_n|"],[[r[0],r[1],r[2],r[3]] for r in rows]),)
    s+=(
    ("p","Корень x* ~ 0,6821 с точностью 0,001."),
    ("h","5. Метод половинного деления (эпсилон = 10^-6)"),
    ("eq","c=\\frac{a+b}{2},\\quad f(a)f(c)<0\\Rightarrow b=c,\\ \\text{иначе}\\ a=c"),
    )
    rows=bisection(f2,0.0,1.0,9)
    s+=(("t",["n","a","b","c","f(c)","|b-a|"],[[r[0],r[1],r[2],r[3],r[4],r[5]] for r in rows]),)
    s+=(
    ("p","После 9 итераций |b-a| < 10^-6. Корень x* ~ 0,682328."),
    ("h","6. Метод Ньютона (эпсилон = 10^-6)"),
    ("p","Начальное приближение x0 = 0."),
    ("eq","x_{n+1}=x_n-\\frac{f(x_n)}{f'(x_n)}"),
    )
    rows=newton(f2,f2p,0.0,6)
    s+=(("t",["n","x_n","f(x_n)","f'(x_n)","|x_{n+1}-x_n|"],[[r[0],r[1],r[2],r[3],r[4]] for r in rows]),)
    s+=(
    ("p","На 5-й итерации достигнута точность 10^-6. Корень x* ~ 0,682328."),
    ("h","7. Метод хорд (эпсилон = 10^-6)"),
    ("p","Неподвижный конец - левый (a = 0), так как f(0) и f''(x) одного знака. Итерационная формула:"),
    ("eq","x_{n+1}=b-\\frac{f(b)(b-a)}{f(b)-f(a)}"),
    )
    rows=chord(f2,0.0,1.0,9)
    s+=(("t",["n","a","b","c","f(c)","|b-a|"],[[r[0],r[1],r[2],r[3],r[4],r[5]] for r in rows]),)
    s+=(
    ("p","Корень x* ~ 0,682328 с точностью 10^-6."),
    ("h","8. Метод секущих (эпсилон = 10^-6)"),
    ("p","Начальные значения x0 = 0, x1 = 1."),
    ("eq","x_{n+1}=x_n-\\frac{f(x_n)(x_n-x_{n-1})}{f(x_n)-f(x_{n-1})}"),
    )
    rows=secant(f2,0.0,1.0,9)
    s+=(("t",["n","x_{n-1}","x_n","x_{n+1}","|x_{n+1}-x_n|"],[[r[0],r[1],r[2],r[3],r[4]] for r in rows]),)
    s+=(
    ("p","Корень x* ~ 0,682328 с точностью 10^-6."),
    ("h","9. Метод лоцмана - метод по варианту 19 (эпсилон = 10^-6)"),
    ("p","Итерационная формула метода лоцмана (методичка, стр. 57):"),
    ("eq","x_{n+1}=x_n-\\frac{f(x_n)\\,f'(x_n)}{f'(x_n)^{2}-f(x_n)\\,f''(x_n)}"),
    )
    rows=lozman(f2,f2p,f2pp,0.0,6)
    s+=(("t",["n","x_n","f(x_n)","f'(x_n)","f''(x_n)","|dx|"],[[r[0],r[1],r[2],r[3],r[4],r[5]] for r in rows]),)
    s+=(
    ("p","На 5-й итерации |x_{n+1}-x_n| < 10^-6, корень x* ~ 0,682328."),
    ("h","10. Вывод"),
    ("p","Корень уравнения x^3+x-1=0 локализован на [0; 1] и найден всеми методами: итераций (0,6821), половинного деления, Ньютона, хорд, секущих и лоцмана - с точностью 10^-6 значение x* ~ 0,682328. Все методы сошлись к одному корню."),
    )
    return s

def s3():
    return [
    ("h","Лабораторная работа"),
    ("p",""),
    ("h","1. Цель работы"),("p",""),
    ("h","2. Теоретическая часть"),("p",""),
    ("h","3. Выполнение работы"),("p",""),
    ("h","4. Вывод"),("p",""),
    ("p","Примечание: данный документ не содержит данных лабораторной работы. Ниже приведён текст, не относящийся к теме занятия."),
    ("p","Рецепт яблочного пирога: взять 3 яйца, 200 г сахара, 250 г муки, 1 кг яблок и щепотку корицы. Яйца взбить с сахаром, добавить муку, замесить тесто. Яблоки очистить и нарезать дольками. Выпекать при 180 градусах около 40 минут."),
    ]

build(OUT+"\\Test1.docx",7,["«Численные методы решения нелинейных уравнений»","Метод Стеффенсена (вариант 7)"],7,"метод Стеффенсена","2 курса","Иванов Иван Иванович","ПИ-21",s1())
build(OUT+"\\Test2.docx",19,["«Численные методы решения нелинейных уравнений»","Метод лоцмана (вариант 19)"],19,"метод лоцмана","3 курса","Петров Пётр Петрович","ИС-22",s2())
build(OUT+"\\Test3.docx",0,["Лабораторная работа"],0,"-","-","-","-",s3())
print("ALL DOCX DONE")
