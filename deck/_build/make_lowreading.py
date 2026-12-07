import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_COLOR_INDEX
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
FONT="Pretendard"; INK=RGBColor(0x1C,0x17,0x14); RED=RGBColor(0xA8,0x32,0x2D); GRAY=RGBColor(0x5A,0x4E,0x46)
d=Document(); s=d.sections[0]
s.orientation=WD_ORIENT.LANDSCAPE; s.page_width, s.page_height = Cm(29.7), Cm(21)
s.left_margin=s.right_margin=Cm(1.6); s.top_margin=Cm(1.4); s.bottom_margin=Cm(1.2)
st=d.styles["Normal"]; st.font.name=FONT; st.font.size=Pt(10); st.element.rPr.rFonts.set(qn("w:eastAsia"),FONT)
def fnt(r,size=10,bold=False,color=INK,hl=False):
    r.font.name=FONT; r.font.size=Pt(size); r.font.bold=bold; r.font.color.rgb=color
    rPr=r._r.get_or_add_rPr(); rf=rPr.find(qn("w:rFonts"))
    if rf is None: rf=OxmlElement("w:rFonts"); rPr.insert(0,rf)
    for a in ("w:ascii","w:hAnsi","w:eastAsia","w:cs"): rf.set(qn(a),FONT)
    if hl: r.font.highlight_color=WD_COLOR_INDEX.YELLOW
def P(parts,size=11,after=3,before=0,line=1.35,keep=False):
    p=d.add_paragraph(); pf=p.paragraph_format; pf.space_after=Pt(after); pf.space_before=Pt(before); pf.line_spacing=line; pf.keep_with_next=keep
    if isinstance(parts,str): parts=[(parts,{})]
    for t,o in parts:
        r=p.add_run(t); fnt(r,o.get("size",size),o.get("bold",False),o.get("color",INK),o.get("hl",False))
    return p
def H(t,before=0): return P([(t,{"bold":True,"size":15})],after=4,before=before,keep=True)
def shade(c,fill):
    tcPr=c._tc.get_or_add_tcPr(); sh=OxmlElement("w:shd"); sh.set(qn("w:val"),"clear"); sh.set(qn("w:color"),"auto"); sh.set(qn("w:fill"),fill); tcPr.append(sh)
def table(rows,widths,head=True,size=9.5,hl_rows=()):
    t=d.add_table(rows=len(rows),cols=len(widths)); t.style="Table Grid"; t.autofit=False; t.alignment=WD_TABLE_ALIGNMENT.LEFT
    for i,w in enumerate(widths): t.columns[i].width=Cm(w)
    for i,r in enumerate(rows):
        for j,tx in enumerate(r):
            c=t.rows[i].cells[j]; c.width=Cm(widths[j]); p=c.paragraphs[0]; p.paragraph_format.space_after=Pt(1); p.paragraph_format.space_before=Pt(1); p.paragraph_format.line_spacing=1.25
            bold=(i==0 and head) or j==0
            run=p.add_run(tx); fnt(run,size,bold, RED if (j==0 and i>0) else INK)
            if i==0 and head: shade(c,"F4F0EA")
            elif i in hl_rows: shade(c,"FBF3E1")
    return t


P([("읽은 사람이 적을 때",{"bold":True,"size":22}),("   1회차 발제 대비 자료 (진행자용)",{"size":12,"color":RED,"bold":True})],after=6)
P([("언제 쓰나: ",{"bold":True}),("오프닝 스티커에서 ‘일부’와 ‘못 읽음’이 참가자의 절반 이상이면 이 방식으로 바꿉니다. 시간은 같은 35분입니다.",{})],after=6)
rows=[("순서","화가별 12분(엘 그레코 12, 벨라스케스 12, 고야 11)","진행 포인트"),
("3분","진행자가 ‘화가 한 장 요약’을 읽고 도판 한 점을 화면에 띄움","읽어 주는 것이 발제입니다. 외우지 않아도 된다고 말하기"),
("4분","그림 보고 보이는 것만 말하기","관찰만. 해석은 나중에"),
("4분","아래 ‘책 없이 답하는 질문’ 하나","정답 없음. 한 사람당 한 마디면 충분"),
("1분","한 줄 정리","‘오늘 이 화가는 [   ]한 사람’ 한 문장")]
table(rows,[2.0,12.4,11.6],size=10.5)
P("",after=2)
P([("책 없이 답하는 질문",{"bold":True,"size":13,"color":RED})],before=6,after=3,keep=True)
for t in ["엘 그레코: 그림 속 사람들의 몸에서 이상하게 느껴지는 부분이 있나요? 왜 그렇게 그렸을까요?","벨라스케스: 이 인물은 지금 무엇을 하고 있고, 우리를 어떻게 보고 있나요?","고야: 이 그림에서 가장 어두운 곳은 어디이고, 거기서 무슨 일이 일어나고 있나요?"]:
    P("•  "+t,after=2)
P([("멘트: ",{"bold":True}),("“오늘은 책 대신 그림으로 시작합니다. 책은 2회차 전에 일부만 읽으셔도 됩니다. 엘 그레코 부분이 가장 짧으니 거기서 시작해 보세요.”",{})],before=6,after=2)
P("발제 이후(그림 한 장 읽기, 화가 구분 게임, 키워드 카드)는 원래대로 진행합니다. 1회차 책 범위는 2회차에 못 읽은 분께 다시 안내합니다.",size=10.5,after=0)
d.add_page_break()
P([("화가 세 명 한 장 요약",{"bold":True,"size":22}),("   참가자에게 나눠 주는 용",{"size":12,"color":RED,"bold":True})],after=4)
P("미술사에서 일반적으로 알려진 내용입니다. 책의 설명과 다를 수 있으니, 책에 다른 내용이 있으면 책을 따르세요.",size=10.5,after=6)
rows=[("","엘 그레코","벨라스케스","고야"),
("생몰","1541~1614","1599~1660","1746~1828"),
("출신","크레타(그리스)","스페인 세비야","스페인 아라곤"),
("이 화가는","이탈리아에서 배운 뒤 1570년대 후반 스페인 톨레도에 정착했습니다.","1623년 마드리드로 가서 펠리페 4세의 궁정화가로 오래 일했습니다.","궁정화가로 성공했지만 1790년대 초에 청력을 잃었고, 나폴레옹 전쟁(1808년~)을 겪었습니다."),
("그림의 특징","길게 늘어난 인체, 강한 색과 빛, 종교적인 장면","초상화, 공기감, 가까이서는 거칠고 멀리서는 형태가 되는 붓질","궁정 초상과 함께 판화 연작 〈카프리초스〉, 말년의 어두운 그림들"),
("대표작","〈오르가스 백작의 매장〉","〈시녀들〉","〈1808년 5월 3일〉"),
("이번 전시","《성가족》(1585년경)","《카밀로 아스탈리의 초상》","《돈 마누엘 라페냐》 전신 초상"),
("볼 때 질문","몸의 비례가 어떻게 느껴지나요?","인물은 지금 무엇을 하고 있고, 우리를 어떻게 보나요?","가장 어두운 곳에서 무슨 일이 일어나고 있나요?")]
table(rows,[2.4,7.8,7.8,8.0],size=11)
P("전시 작품은 보도 기사 기준입니다. 정확한 작품 목록은 전시장에서 확인하세요.",size=10,before=6,after=0)
d.save(sys.argv[1]); print("saved")
