from pathlib import Path
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
import re, shutil

OUT = Path('outputs')
v14 = next(p for p in OUT.glob('*v14.pptx') if not p.name.startswith('~$'))
v13 = next(p for p in OUT.glob('*v13.pptx') if not p.name.startswith('~$'))
prs = Presentation(v14)
src = Presentation(v13)
EMU = 914400
FONT = 'OPPO Sans 4.0'

def inch(v): return int(v*EMU)
def rgb(h):
    h=h.strip('#')
    return RGBColor(int(h[:2],16), int(h[2:4],16), int(h[4:],16))

TEXT=rgb('0F1B33'); MUTED=rgb('5D6B80'); AXIS=rgb('2C5E9F')
BAR_SAT=rgb('8FB7E6'); BAR_SAT_LOW=rgb('DCE5EE')
BAR_LINE=rgb('8ADBAF'); STRONG=rgb('8FB7E6'); MID=rgb('DCE5EE'); WEAK=rgb('D3D3D3')
RED=rgb('FF0000'); ORANGE=rgb('F0A33A'); PURPLE=rgb('E8E0FA')
BLUE=rgb('D9E9FA'); BLUE_DARK=rgb('2B6FD6'); ROW=rgb('F2F7FD')
GREEN=rgb('A4F5C9')
num_re=re.compile(r'[-+]?\d+(?:\.\d+)?')

def parse_num(s):
    m=num_re.search(str(s).replace('↓','').replace('↑',''))
    return float(m.group()) if m else None

def remove_shape(sh): sh._element.getparent().remove(sh._element)

def remove_slide(prs, idx0):
    sldIdLst=prs.slides._sldIdLst; slides=list(sldIdLst)
    rId=slides[idx0].rId; prs.part.drop_rel(rId); sldIdLst.remove(slides[idx0])

# remove trailing blank slides only
for idx in range(len(prs.slides)-1, -1, -1):
    slide=prs.slides[idx]
    has_txt=any(getattr(s,'has_text_frame',False) and s.text_frame.text.strip() for s in slide.shapes)
    has_tbl=any(getattr(s,'has_table',False) for s in slide.shapes)
    if idx > 0 and not has_txt and not has_tbl:
        remove_slide(prs, idx)

# Template from current slide 4 A/B panels
tmpl=prs.slides[3]
def txt_of(sh): return sh.text_frame.text.strip() if getattr(sh,'has_text_frame',False) else ''

def find_text_shape(slide, text, left_max=None, left_min=None):
    for sh in slide.shapes:
        if txt_of(sh)==text:
            if left_max is not None and sh.left > left_max: continue
            if left_min is not None and sh.left < left_min: continue
            return sh
    return None

A_table_tmpl=None; B_table_tmpl=None
for sh in tmpl.shapes:
    if getattr(sh,'has_table',False):
        if sh.left < inch(6.5): A_table_tmpl=sh
        else: B_table_tmpl=sh
A_LABEL=find_text_shape(tmpl,'特性组合')
B_LABEL=find_text_shape(tmpl,'“特性-收益”速览', left_min=inch(6))
A_CALLOUT=None
for sh in tmpl.shapes:
    t=txt_of(sh)
    if '满意度：' in t and sh.left < inch(6.8):
        A_CALLOUT=sh
        break

# geometry constants from A template
A_X=A_table_tmpl.left; A_W=A_table_tmpl.width; A_TABLE_Y=A_table_tmpl.top; A_TABLE_H=A_table_tmpl.height
B_X=B_table_tmpl.left if B_table_tmpl else inch(7.044); B_W=B_table_tmpl.width if B_table_tmpl else inch(5.52)
B_TABLE_Y=B_table_tmpl.top if B_table_tmpl else inch(5.343); B_TABLE_H=B_table_tmpl.height if B_table_tmpl else inch(1.086)
A_LABEL_Y=A_LABEL.top if A_LABEL else inch(1.786)
B_LABEL_Y=B_LABEL.top if B_LABEL else inch(5.045)

# chart geometries from A template
A_SAT_LEFT=inch(0.798); A_SAT_TOP=inch(3.818); A_SAT_BOTTOM=inch(5.138); A_SAT_WIDTH=inch(2.767)
A_PER_LEFT=inch(0.798); A_PER_TOP=inch(5.682); A_PER_BOTTOM=inch(6.551); A_PER_WIDTH=inch(2.767)

# B template chart geometries
B_SAT_LEFT=inch(7.102); B_SAT_TOP=inch(1.944); B_SAT_BOTTOM=inch(3.264); B_SAT_WIDTH=inch(5.52)
B_PER_LEFT=inch(7.102); B_PER_TOP=inch(3.636); B_PER_BOTTOM=inch(4.516); B_PER_WIDTH=inch(5.52)

def set_font_shape(sh):
    if getattr(sh,'has_text_frame',False):
        for p in sh.text_frame.paragraphs:
            p.font.name=FONT
            for r in p.runs: r.font.name=FONT
    if getattr(sh,'has_table',False):
        tbl=sh.table
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.text_frame.paragraphs:
                    p.font.name=FONT
                    for r in p.runs: r.font.name=FONT

def add_text(slide,x,y,w,h,text,size=6,bold=False,color=TEXT,align=None,rot=0):
    sh=slide.shapes.add_textbox(x,y,w,h); sh.rotation=rot
    tf=sh.text_frame; tf.clear(); tf.margin_left=Pt(0); tf.margin_right=Pt(0); tf.margin_top=Pt(0); tf.margin_bottom=Pt(0)
    p=tf.paragraphs[0]; p.text=str(text)
    if align is not None: p.alignment=align
    p.font.name=FONT; p.font.size=Pt(size); p.font.bold=bold; p.font.color.rgb=color
    return sh

def add_axis(slide,x1,y1,x2,y2):
    sh=slide.shapes.add_connector(1,x1,y1,x2,y2)
    sh.line.color.rgb=AXIS; sh.line.width=Pt(1.15)
    return sh

def add_bar(slide,x,y,w,h,color):
    sh=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,x,y,w,max(h,1))
    sh.fill.solid(); sh.fill.fore_color.rgb=color
    sh.line.color.rgb=BAR_LINE; sh.line.width=Pt(0.2)
    return sh

def add_label(slide,x,y,w,text):
    sh=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,x,y,w,inch(0.227 if text=='特性组合' else 0.26))
    sh.fill.solid(); sh.fill.fore_color.rgb=BLUE
    sh.line.color.rgb=rgb('C9DAEF'); sh.line.width=Pt(0.7)
    tf=sh.text_frame; tf.clear(); tf.margin_left=Pt(6); tf.margin_right=Pt(6); tf.margin_top=Pt(1); tf.margin_bottom=Pt(1)
    p=tf.paragraphs[0]; p.text=text; p.alignment=PP_ALIGN.CENTER
    p.font.name=FONT; p.font.size=Pt(8); p.font.bold=True; p.font.color.rgb=BLUE_DARK
    return sh

def source_tables(slide):
    out=[]
    for sh in slide.shapes:
        if getattr(sh,'has_table',False):
            tbl=sh.table
            if len(tbl.columns)>1 and tbl.cell(0,0).text.strip() in {'编码','设计编码'} and tbl.cell(0,len(tbl.columns)-1).text.strip()=='满意度':
                headers=[tbl.cell(0,c).text.strip().replace('\n',' ') for c in range(len(tbl.columns)-1)]
                rows=[]; sats=[]; items=[]
                for r in range(1,len(tbl.rows)):
                    row=[]
                    for c in range(len(tbl.columns)-1):
                        row.append(tbl.cell(r,c).text.strip().replace('\n',' '))
                    rows.append(row)
                    sats.append(parse_num(tbl.cell(r,len(tbl.columns)-1).text))
                for c in range(1,len(tbl.columns)-1):
                    vals=[]
                    for r in range(1,len(tbl.rows)):
                        txt=tbl.cell(r,c).text.strip()
                        val=parse_num(txt)
                        if val is not None and ('√' in txt or '×' in txt or '✕' in txt): vals.append(val)
                    if vals: items.append((headers[c], sum(vals)/len(vals)))
                out.append((sh.left,headers,rows,sats,items))
    return [(h,r,s,i) for _,h,r,s,i in sorted(out,key=lambda x:x[0])]

def clean_symbol(txt):
    t=str(txt)
    if '√' in t: return '√'
    if '×' in t or '✕' in t: return '×'
    if '〇' in t or '○' in t: return '〇'
    return ''

def code_base(txt):
    return txt.replace('baseline','base')

def build_table(slide,x,y,w,h,headers,rows,panel='A'):
    nrows=len(rows)+1; ncols=len(headers)
    shape=slide.shapes.add_table(nrows,ncols,x,y,w,h)
    tbl=shape.table
    # column widths: first column wider, rest equal
    first = int(w*(0.27 if panel=='A' else 0.30))
    tbl.columns[0].width=first
    rest=max(ncols-1,1)
    for c in range(1,ncols): tbl.columns[c].width=int((w-first)/rest)
    each=int(h/nrows)
    for r in range(nrows): tbl.rows[r].height=each
    for r in range(nrows):
        for c in range(ncols):
            cell=tbl.cell(r,c); cell.margin_left=Pt(1); cell.margin_right=Pt(1); cell.margin_top=Pt(0); cell.margin_bottom=Pt(0)
            cell.fill.solid()
            if r==0: cell.fill.fore_color.rgb=BLUE
            else:
                code=rows[r-1][0].replace('（','(').replace('）',')').lower()
                if code.endswith('baseline') or code.endswith('base'):
                    cell.fill.fore_color.rgb=PURPLE
                else:
                    cell.fill.fore_color.rgb=ROW
            tf=cell.text_frame; tf.clear(); tf.vertical_anchor=MSO_ANCHOR.MIDDLE
            p=tf.paragraphs[0]; p.alignment=PP_ALIGN.CENTER
            if r==0:
                p.text='组合编码' if c==0 else headers[c]
                p.font.size=Pt(5.5 if c>0 else 6)
                p.font.bold=True
            else:
                p.text=code_base(rows[r-1][0]) if c==0 else clean_symbol(rows[r-1][c])
                p.font.size=Pt(7 if c==0 else 8)
                p.font.bold=(c==0)
            p.font.name=FONT; p.font.color.rgb=TEXT
    return shape

def short_label(name):
    repl={'Wallpaper Scaling':'Wall. Scaling','Wallpaper Blur':'Wall. Blur','Wallpaper Blur（动态）':'Wall. Blur','Icon Opacity':'Icon Opacity','Dock Blur':'Dock Blur','Folder&Widget Blur':'F&W Blur','Folder&Widget Background Blur':'F&W Blur','3D Transform':'3D Transform','Icon Blur':'Icon Blur','Icon Blur（动态）':'Icon Blur','Icon Scaling':'Icon Scaling','Exit Transition':'Exit Trans.','Blend Blur':'Blend Blur'}
    return repl.get(name,name[:12])

def draw_satisfaction(slide,left,top,bottom,width,codes,vals,compact=True):
    ymin,ymax=5.3,6.3
    add_axis(slide,left,top,left,bottom); add_axis(slide,left,bottom,left+width,bottom)
    add_text(slide,left-inch(0.44),top+inch(0.05),inch(0.33),inch(0.13),'满意度',5.5,True,TEXT,PP_ALIGN.RIGHT)
    add_text(slide,left+width-inch(0.36),bottom+inch(0.05),inch(0.36),inch(0.11),'组合编码',5.2,True,TEXT,PP_ALIGN.RIGHT)
    for val in [5.3,5.8,6.3]:
        yy=top+int((bottom-top)*(1-(val-ymin)/(ymax-ymin)))
        add_text(slide,left-inch(0.28),yy-inch(0.05),inch(0.16),inch(0.10),f'{val:.1f}',4.8,False,MUTED,PP_ALIGN.RIGHT)
    data=[(c,v) for c,v in zip(codes,vals) if v is not None]
    if not data: return
    n=len(data); bar_w=min(inch(0.24),int(width/(n*2.6)))
    for i,(code,val) in enumerate(data):
        cx=left+int((i+0.5)*width/n)
        bh=int((bottom-top)*max(0,min(1,(val-ymin)/(ymax-ymin))))
        bx=cx-bar_w//2; by=bottom-bh
        add_bar(slide,bx,by,bar_w,bh,BAR_SAT if val>=5.8 else BAR_SAT_LOW)
        add_text(slide,bx-inch(0.05),by-inch(0.15),bar_w+inch(0.10),inch(0.12),f'{val:.2f}',5.3,True,RED if val<5.8 else TEXT,PP_ALIGN.CENTER)
        lab=code_base(code).replace('（','(').replace('）',')')
        add_text(slide,cx-inch(0.33),bottom+inch(0.10),inch(0.66),inch(0.10),lab,4.6,False,TEXT,PP_ALIGN.CENTER,rot=330)

def draw_perception(slide,left,top,bottom,width,items):
    ymin,ymax=0.4,2.0
    add_axis(slide,left,top,left,bottom); add_axis(slide,left,bottom,left+width,bottom)
    add_text(slide,left-inch(0.44),top+inch(0.05),inch(0.38),inch(0.13),'感知分数',5.5,True,TEXT,PP_ALIGN.RIGHT)
    add_text(slide,left+width-inch(0.36),bottom+inch(0.05),inch(0.36),inch(0.11),'感知强度',5.2,True,TEXT,PP_ALIGN.RIGHT)
    for val in [0.4,0.8,1.2,1.6,2.0]:
        yy=top+int((bottom-top)*(1-(val-ymin)/(ymax-ymin)))
        add_text(slide,left-inch(0.28),yy-inch(0.05),inch(0.16),inch(0.10),f'{val:.1f}',4.8,False,ORANGE if val in [0.8,1.2] else MUTED,PP_ALIGN.RIGHT)
    groups=[('强感知',[it for it in items if it[1]>1.2]),('中感知',[it for it in items if 0.8<=it[1]<=1.2]),('弱感知',[it for it in items if it[1]<0.8])]
    flat=[]; centers=[]
    for g,arr in groups:
        start=len(flat); flat.extend(arr)
        if arr: centers.append((g,start,start+len(arr)-1))
    n=len(flat)
    if not n: return
    bar_w=min(inch(0.22),int(width/(n*2.7)))
    for i,(name,val) in enumerate(flat):
        cx=left+int((i+0.5)*width/n)
        bh=int((bottom-top)*max(0,min(1,(val-ymin)/(ymax-ymin))))
        bx=cx-bar_w//2; by=bottom-bh
        color=BAR_SAT if val>1.2 else (MID if val>=0.8 else WEAK)
        add_bar(slide,bx,by,bar_w,bh,color)
        add_text(slide,bx-inch(0.05),by-inch(0.15),bar_w+inch(0.10),inch(0.12),f'{val:.2f}',5.1,True,RED if val<0.8 else TEXT,PP_ALIGN.CENTER)
        add_text(slide,cx-inch(0.28),bottom+inch(0.07),inch(0.56),inch(0.10),short_label(name),4.6,False,TEXT,PP_ALIGN.CENTER,rot=330)
    for g,a,b in centers:
        cx=left+int(((a+b+1)/2)*width/n)
        add_text(slide,cx-inch(0.20),bottom+inch(0.30),inch(0.40),inch(0.12),g,5.0,True,TEXT,PP_ALIGN.CENTER)

def clear_scene_panel(slide,left_limit,right_limit):
    for sh in list(slide.shapes):
        if getattr(sh,'has_text_frame',False):
            txt=sh.text_frame.text.strip()
        else: txt=''
        # keep title/platform/top conclusion/step buttons/watermarks
        if sh.top < inch(1.82) or sh.top > inch(7.05):
            continue
        if left_limit <= sh.left <= right_limit:
            remove_shape(sh)

def add_callout_like_template(slide,text):
    if not A_CALLOUT: return
    sh=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,A_CALLOUT.left,A_CALLOUT.top,A_CALLOUT.width,A_CALLOUT.height)
    sh.fill.solid(); sh.fill.fore_color.rgb=rgb('FFFFFF')
    sh.line.color.rgb=rgb('E6E6E6'); sh.line.width=Pt(0.8)
    try:
        sh.shadow.inherit=False
    except Exception: pass
    tf=sh.text_frame; tf.clear(); tf.margin_left=Pt(16); tf.margin_right=Pt(10); tf.margin_top=Pt(12); tf.margin_bottom=Pt(8)
    for pi,line_txt in enumerate(text.split('\n')):
        p=tf.paragraphs[0] if pi==0 else tf.add_paragraph()
        p.text=line_txt; p.font.name=FONT; p.font.size=Pt(8.5); p.font.bold=line_txt.endswith('：'); p.font.color.rgb=TEXT

def platform_tables(slide):
    tables=[]
    for sh in slide.shapes:
        if getattr(sh,'has_table',False):
            tables.append(sh)
    return tables

v14_scene=[4,7,10,13,16]
v13_scene=[5,8,11,14,17]
for tgt, src_no in zip(v14_scene,v13_scene):
    slide=prs.slides[tgt-1]
    data=source_tables(src.slides[src_no-1])
    # Clear A and B data areas, keeping top texts.
    clear_scene_panel(slide, inch(0.25), inch(6.85))
    clear_scene_panel(slide, inch(6.85), inch(13.0))
    # A panel
    if data:
        headers,rows,sats,items=data[0]
        add_label(slide,A_X,A_LABEL_Y,A_W,'特性组合')
        build_table(slide,A_X,A_TABLE_Y,A_W,A_TABLE_H,headers,rows,'A')
        draw_satisfaction(slide,A_SAT_LEFT,A_SAT_TOP,A_SAT_BOTTOM,A_SAT_WIDTH,[r[0] for r in rows],sats)
        draw_perception(slide,A_PER_LEFT,A_PER_TOP,A_PER_BOTTOM,A_PER_WIDTH,items)
        add_callout_like_template(slide,'满意度：\n• 特性叠加过多，用户满意度显著降低\n• 在现有基础上减少特性，用户满意度变化不大\n感知强度：\n• 强感知特性建议保留\n• 弱感知特性可删除')
    # B panel, use current B side style/positions, simplified symbol table + same font.
    if len(data)>1:
        headers,rows,sats,items=data[1]
        add_label(slide,B_X,B_LABEL_Y,B_W,'“特性-收益”速览')
        build_table(slide,B_X,B_TABLE_Y,B_W,B_TABLE_H,headers,rows,'B')
        draw_satisfaction(slide,B_SAT_LEFT,B_SAT_TOP,B_SAT_BOTTOM,B_SAT_WIDTH,[r[0] for r in rows],sats)
        draw_perception(slide,B_PER_LEFT,B_PER_TOP,B_PER_BOTTOM,B_PER_WIDTH,items)

# Full deck font pass
for slide in prs.slides:
    for sh in slide.shapes:
        set_font_shape(sh)
for layout in prs.slide_layouts:
    for sh in layout.shapes:
        set_font_shape(sh)

outfile = OUT/'动效特性分级研究_按原大纲优化版_v14_按A平台套版.pptx'
prs.save(outfile)
print('saved', outfile, 'slides', len(prs.slides))
