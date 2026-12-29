"""Build an intentionally inconsistent bilingual manual. All data are fictional."""
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.oxml.ns import qn
from docx.oxml import OxmlElement as O
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from datetime import datetime
from pathlib import Path
from PIL import Image,ImageDraw,ImageFont
from io import BytesIO
from zipfile import ZipFile,ZIP_DEFLATED,ZipInfo
import os
base=Path(__file__).resolve().parents[1]
def diagram():
    # A dimensioned cross-section made of lines, points and measures.
    img=Image.new("RGB",(1540,415),"#f2f5f6")
    draw=ImageDraw.Draw(img)
    ink='#274052'; teal='#007969';rule='#8aa1a7'
    face=os.environ.get("SAMPLE_FONT","arial.ttf")
    def label(x,y,s,color=ink,size=30):
        draw.text((x,y),s,font=ImageFont.truetype(face,size),fill=color,anchor='mm')
    def line(points,c=ink,w=4):
        draw.line(points,fill=c,width=w,joint="curve")
    def dim(x1,x2,y):
        line([(x1,y),(x2,y)],teal,3)
        for x,d in [(x1,1),(x2,-1)]:
            draw.polygon([(x,y),(x+16*d,y-6),(x+16*d,y+6)],fill=teal)
            line([(x,y-20),(x,y+26)],teal,3)
    draw.rectangle([0,310,1540,415],fill='#d5ecea')
    for i in range(0,1500,98):
        line([(i,310),(i+24,303),(i+49,310),(i+73,317),(i+98,310)],teal,3)
    draw.rectangle((380,-5,630,420),fill='#dce4e7',outline=ink,width=4)
    for y in range(-200,500,42):
        line([(384,y),(626,y+205)],rule,2)
    draw.rectangle((592,95,977,122),fill='#9cb1bb',outline=ink,width=4)
    draw.rectangle((891,65,1001,151),fill=ink,outline=ink,width=4)
    draw.rectangle((922,151,970,240),fill='#cdeddf',outline=ink,width=4)
    line([(946,239),(946,410)],teal,3)
    line([(922,240),(887,310)],teal,3);line([(970,240),(1005,310)],teal,3)
    line([(630,135),(630,290)],teal,2)
    dim(630,946,260)
    label(788,224,'60 mm',teal,32)
    label(191,189,'Pier face');line([(282,190),(400,190)])
    label(1225,82,'Probe P1');line([(1007,83),(1130,83)])
    label(1265,247,'Water level',teal)
    line([(1175,247),(1126,247),(1073,309)],teal,3)
    buf=BytesIO();img.save(buf,'PNG');buf.seek(0)
    return buf
doc=Document()
sec=doc.sections[0];sec.page_width=Inches(8.5);sec.page_height=Inches(11)
sec.left_margin=sec.right_margin=sec.top_margin=sec.bottom_margin=Inches(1)
for k in ["Normal","Title","Heading 1","Caption"]:
    st=doc.styles[k]
    st.font.name="Calibri"; st.font.size=Pt(11);st.font.color.rgb=RGBColor.from_string("27374B")
    st.element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),"Microsoft YaHei")
def para(value,style="Normal",size=10,center=False):
    p=doc.add_paragraph(style=style);r=p.add_run(value);r.font.size=Pt(size)
    p.paragraph_format.space_before=Pt(1);p.paragraph_format.space_after=Pt(8)
    if center:p.alignment=Align.CENTER
    return p
def table(rows):
    tb=doc.add_table(rows=0,cols=3);tb.style='Table Grid'
    tb.autofit=False
    for i,w in enumerate([1.55,2.75,2.20]):tb.columns[i].width=Inches(w)
    for cells in rows:
        row=tb.add_row()
        for ci,(cell,v) in enumerate(zip(row.cells,cells)):
            cell.width=tb.columns[ci].width
            p=cell.paragraphs[0];r=p.add_run(v);r.font.size=Pt([10,11,12][ci])
def foot():
    p=sec.footer.paragraphs[0]
    r=p.add_run("North Pier    /    Training example    ·    教学示例                                           ");r.font.size=Pt(9)
    field=O("w:fldSimple");field.set(qn("w:instr"),"PAGE");p._p.append(field)
para("Pier sensor guide  桥墩传感器指南","Title",18)
para("1   Probe position  探头位置","Heading 1",13)
para("Place the probe axis 60 mm from the pier face. Record the offset before logging.",size=12)
para("探头中心轴距桥墩表面 80 mm。开始记录前，先登记偏移量。",size=9)
p=doc.add_paragraph();p.add_run().add_picture(diagram(),width=Inches(6.42))
para("Figure 1. Probe position at the north pier.","Caption",10)
para("图 2　北侧桥墩的探头位置。","Caption",12,True)
para("2   Field record  现场记录","Heading 1",15)
table([["Field","English","简体中文"],["P1","Probe offset, 60 mm","探头偏移量 60 mm"],["R1","Record every 5 min","每 5 min 记录一次"],["R2","Keep 3 readings","保留 3 组读数"]])
para("These values are fictional and are for layout practice only.",size=9)
para("以上数据是用于排版练习的虚构示例。",size=11)
p=para("3   File handoff  数据交接","Heading 1",10);p.paragraph_format.page_break_before=True
para("Keep {probe_id} in the file name and export a UTF-8 CSV.",size=12)
para("文件名保留 {sensor_id}，并导出 UTF-8 CSV 文件。",size=10)
para("Compare the first and last 3 entries with the field notebook.",size=11)
para("将开头和末尾各 3 条数据与现场记录本核对。",size=10)
para("4   Review checklist  复核清单","Heading 1",15)
table([["Code","English","简体中文"],["A","Confirm the probe ID","确认探头编号"],["B","Check the time zone","检查时区"],["C","Record missing values","登记缺失值"]])
para("Log each correction and keep the original file for comparison.",size=10)
para("记录每一项修改，并保存原始文件以便对比。",size=11)
foot()
meta=doc.core_properties
meta.author="";meta.last_modified_by="";meta.comments="";meta.title="Pier sensor guide / Fictional training example"
meta.created=meta.modified=datetime(2025,1,1,12,0,0)
temp=BytesIO();doc.save(temp)
with ZipFile(temp) as src, ZipFile(base/"examples/field-guide.docx","w") as dst:
    for name in src.namelist():
        srcinfo=ZipInfo(name,(2025,1,1,0,0,0));srcinfo.compress_type=ZIP_DEFLATED
        dst.writestr(srcinfo,src.read(name))
