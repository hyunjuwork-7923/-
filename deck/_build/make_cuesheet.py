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

P([("1회차 큐시트",{"bold":True,"size":22}),("   12/16(수) 19:00~21:30 · 오픈 18:30 · 화가 세 명 얼굴부터 익히기",{"size":12,"color":RED,"bold":True})],after=6)
rows=[("시간","길이","내용","진행 포인트","준비물"),
("18:00","30분","도착, 세팅","의자 10+1석, 화면 연결 확인, 다과 진열, 이름표와 자기평가지 입구 배치","TV·케이블, 다과, 이름표, 펜"),
("18:30","30분","오픈, 입장","이름표(번호 기재) 쓰기 → 자기평가지 작성(5분) → 다과. 읽은 정도 스티커 붙이기","자기평가지, 스티커"),
("18:55","5분","마감 안내","자리 안내. 화면에 ‘오늘 순서’ 띄우기",""),
("19:00","3분","진행자 소개","아래 멘트. 질문으로 시작해 손 들게 하기","멘트 (3쪽)"),
("19:03","12분","참가자 소개","1인 1분. ① 이름과 하는 일(공개 가능한 범위) ② 어떻게 알고 신청했는지 ③ 전시 경험 한 줄. 신청 경로는 진행자가 표에 체크","소개 질문 카드, 경로 체크표"),
("19:15","5분","읽은 정도 확인, 오늘 순서","스티커로 확인(손들기 대신). ‘못 읽어도 괜찮다’ 말하기. 오늘 4가지 활동 안내","스티커"),
("19:20","35분","화가별 발제","엘 그레코 12분, 벨라스케스 12분, 고야 11분. 화가마다 진행자 정리 2분 + 질문 대화","발제문 페이퍼, 책, 화면"),
("19:55","10분","휴식","다과. 이름표 확인",""),
("20:05","35분","그림 한 장 천천히 읽기","2분 침묵 관찰 → 보이는 것만 말하기 10분 → 빛과 어둠은 어디인가 10분 → 한 줄 제목 10분 → 3분 해설 틀 소개 3분","그림 한 점(진행자가 미리 선정)"),
("20:40","25분","화가 구분 게임","도판만 보고 누구 그림인지 맞히기. 이유 한 줄. 도판 15장, 장당 1.5분","도판 슬라이드 15장 (미제작)"),
("21:05","25분","키워드 카드, 정리","카드 3장 작성 10분 → 한 장씩 공유 10분 → 2회차 안내 5분(읽을 범위, 연표 연도 5개 메모)","키워드 카드, 필기구"),
("21:30","","종료","퇴장 인사. 사진 촬영과 후기 사용 동의 확인",""),
("~22:00","30분","버퍼, 정리","뒷정리, 질문 받기, 쓰레기 정리","봉투, 물티슈")]
table(rows,[2.1,1.5,3.9,12.4,6.2],size=11,hl_rows=(4,5,6))
P("옅게 색칠한 세 줄이 새로 들어간 오프닝입니다. 자기평가를 입장 때 미리 쓰게 해서 오프닝에 시간을 냈고, 발제는 40분에서 35분으로 줄였습니다.",size=10,before=6,after=0)
d.add_page_break()

H("준비물 체크리스트")
rows=[("구분","항목","수량·메모"),
("공간","TV(또는 화면)와 연결 케이블, 의자, 테이블","의자 11석(참가자 10 + 진행자). 화면 연결은 전날 한 번 확인"),
("참가자 자료","발제문 페이퍼 (읽을 범위와 질문, 인쇄)","12부. 읽을 범위와 질문이 있는 한 장"),
("","이름표와 펜","12개. 번호를 적어 자기평가지와 짝을 맞춤"),
("","자기평가지 (3문항, 5점)","12장. 3회차에 같은 종이로 다시 씀"),
("","키워드 카드 (메모지)","36장 이상. 참가자당 3장"),
("","읽은 정도 스티커","3색: 다 읽음, 일부, 못 읽음"),
("진행","도판 슬라이드 15장 (화가 구분 게임)","미제작. 이미지 확보가 필요함"),
("","그림 한 점 (그림 한 장 읽기용)","진행자가 미리 선정해서 화면에 띄움"),
("","진행자용 책, 시계나 타이머","시간 관리용"),
("","신청 경로 체크표, 참가자 소개 질문 카드","경로는 다음 기수 모집에 쓸 자료"),
("다과","음료(물, 차, 커피), 간식","10명분. 알레르기 조사 결과를 확인. 쓰레기봉투와 물티슈"),
("기타","사진 촬영과 후기 사용 동의 확인 방법","퇴장 때 구두로 확인하거나 설문에 한 문항")]
table(rows,[2.6,10.6,12.9],size=10.5)
P("",after=2)
P([("자기평가지 3문항 (1점 전혀 아니다 ~ 5점 매우 그렇다)",{"bold":True,"size":11})],before=4,after=2,keep=True)
for q in ["엘 그레코, 벨라스케스, 고야의 작품을 보고 누구 그림인지 구분할 수 있다.","스페인 미술을 시대 순서로 연결해서 설명할 수 있다.","그림 한 점을 3분 동안 내 말로 설명할 수 있다."]:
    P("•  "+q,after=1)
d.add_page_break()

H("멘트와 질문")
P([("1. 진행자 소개 (3분)",{"bold":True,"size":12,"color":RED})],after=3,keep=True)
P("노란 칸은 직접 채우세요. 제가 모르는 이력이라 지어내지 않았습니다.",size=9,after=3)
P([("(질문으로 시작) 전시장에서 그림을 볼 때 설명문을 먼저 읽는 분, 그림을 먼저 보는 분, 손 들어 주세요. (30초)",{})],after=2)
P([("안녕하세요, 문득클럽에서 이 모임을 진행하는 ",{}),("[이름]",{"hl":True}),("입니다. 디자인을 전공했고, 지금은 전시와 상품을 기획하는 일을 합니다. ",{}),("[최근 해본 전시나 상품 한두 개, 숫자와 함께]",{"hl":True}),(" 전시를 만드는 쪽에 있다 보니, 작품 하나가 어떤 맥락에서 어떻게 보이도록 놓였는지를 늘 봅니다. ",{}),("[그 일을 하며 배운 장면 하나]",{"hl":True})],after=2)
P("오늘 저는 스페인 미술을 가르치는 사람이 아니라 같이 읽는 사람입니다. 그래서 정답 대신 질문을 가져왔습니다. 이 모임이 끝날 때쯤 그림 한 점을 3분 동안 자기 말로 설명하는 것이 목표이고, 오늘이 첫 번째입니다.",after=4)
P([("흥미를 끄는 방법",{"bold":True,"size":10})],after=1,keep=True)
for t in ["이력은 직함보다 장면 하나로 말합니다. 예: 작품 하나를 놓는 위치 때문에 일어난 일.","숫자 하나를 넣습니다(몇 개의 전시, 몇 년). 단, 사실만.","모임과 연결되는 한 문장으로 끝냅니다."]:
    P("•  "+t,size=10.5,after=2)
P([("2. 참가자 소개 (1인 1분)",{"bold":True,"size":12,"color":RED})],before=8,after=3,keep=True)
for t in ["진행자가 먼저 소개한 방식으로 짧게 시범을 보입니다.","질문 세 개: ① 이름이나 부르고 싶은 호칭, 하는 일(공개할 수 있는 범위만) ② 어떻게 알고 신청했는지 ③ 전시를 보면 어떤 편인지 한 줄","공개하기 싫은 부분은 건너뛰어도 된다고 먼저 말합니다.","신청 경로(당근, 인스타, 지인, 기타)를 진행자가 표에 체크합니다. 다음 기수 모집에 씁니다."]:
    P("•  "+t,size=10.5,after=2)
P([("3. 책 읽은 정도 확인 (손들기 대신 스티커)",{"bold":True,"size":12,"color":RED})],before=8,after=3,keep=True)
P("“오늘 읽은 범위를 이름표 뒷면에 스티커로 표시해 주세요. 다 읽으신 분도, 일부만 읽으신 분도, 못 읽으신 분도 모두 괜찮습니다. 발제 때 핵심은 제가 먼저 짚겠습니다.”",size=10.5,after=3)
P("스티커 분포를 보고 발제 때 진행자 정리를 길게 할지 짧게 할지 정합니다.",size=10.5,after=0)
d.save(sys.argv[1]); print("saved")
