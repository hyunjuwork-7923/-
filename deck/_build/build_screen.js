// 1회차 화면 자료: 오늘 순서, 화가 소개, 그림 한 장 읽기, 화가 구분 게임 15장과 정답. 도판 칸은 비어 있음.
const pptxgen = require("pptxgenjs");
const { applyTheme } = require("/root/.claude/skills/synced/b5915536-3fe3-4a22-9798-2179749b4aa4_c0048d07-4707-4906-bf38-1c686d3188cc/pptx/scripts/apply_theme.js");
const FONT = "Pretendard";
const THEME = { name: "Spain Light and Dark", headFontFace: FONT, bodyFontFace: FONT,
  colors: { dk1:"1C1714", lt1:"FFFFFF", dk2:"3A2D26", lt2:"F4F0EA", accent1:"C8932B", accent2:"A8322D", accent3:"2E4A5A", accent4:"7C8A4A", accent5:"8C5A3C", accent6:"5B4B7A", hlink:"A8322D", folHlink:"5B4B7A" } };
const pres = new pptxgen(); pres.layout = "LAYOUT_WIDE"; pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
pres.title = "문득클럽 1회차 화면 자료";
const C = pres.SchemeColor;
pres.defineSlideMaster({ title: "DARK", background: { color: C.text1 }, objects: [{ placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.0, w: 11.5, h: 2.0, fontSize: 48, bold: true, color: C.background1, align: "left", valign: "top", margin: 0 }, text: "" } }] });
pres.defineSlideMaster({ title: "LIGHT", background: { color: C.background1 }, objects: [
  { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.35, w: 12.1, h: 0.85, fontSize: 34, bold: true, color: C.text1, align: "left", valign: "middle", margin: 0 }, text: "" } },
  { text: { text: "문득클럽 · 스페인 미술 1회차", options: { x: 0.6, y: 6.95, w: 6, h: 0.3, fontSize: 12, color: C.text2, margin: 0, isTextBox: true } } }], slideNumber: { x: 12.2, y: 6.95, w: 0.5, h: 0.3, fontSize: 12, color: C.text2 } });
const T = (s, t, o) => s.addText(t, Object.assign({ isTextBox: true, margin: 0, valign: "top", color: C.text1 }, o));
const card = (s, x, y, w, h, fill, name, r) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: r || 0.12, fill: { color: fill }, line: { type: "none" }, objectName: name });
const frame = (s, x, y, w, h, label) => { card(s, x, y, w, h, C.background2, "도판-칸", 0.08); T(s, label, { x, y, w, h, fontSize: 18, color: C.text2, align: "center", valign: "middle" }); };

// 1 표지
let s = pres.addSlide({ masterName: "DARK" });
T(s, "문득클럽 · 스페인 미술 모임", { x: 0.8, y: 1.0, w: 10, h: 0.5, fontSize: 20, bold: true, color: C.accent1 });
s.addText("1회차: 화가 세 명 얼굴부터 익히기", { placeholder: "title" });
T(s, "12/16 (수) 19:00~21:30", { x: 0.8, y: 4.3, w: 10, h: 0.5, fontSize: 24, color: C.background1 });

// 2 오늘 순서
s = pres.addSlide({ masterName: "LIGHT" }); s.addText("오늘 순서", { placeholder: "title" });
[["19:00", "소개와 인사"], ["19:20", "화가 세 명 이야기"], ["19:55", "쉬는 시간"], ["20:05", "그림 한 장 천천히 읽기"], ["20:40", "화가 구분 게임"], ["21:05", "키워드 카드와 마무리"]].forEach((r, i) => {
  const y = 1.45 + i * 0.85;
  card(s, 0.6, y, 12.15, 0.72, i % 2 ? C.background1 : C.background2, "순서-" + i);
  T(s, r[0], { x: 0.9, y, w: 1.8, h: 0.72, fontSize: 24, bold: true, color: C.accent2, valign: "middle" });
  T(s, r[1], { x: 2.9, y, w: 9.5, h: 0.72, fontSize: 26, valign: "middle" });
});

// 3 약속
s = pres.addSlide({ masterName: "LIGHT" }); s.addText("오늘의 약속", { placeholder: "title" });
T(s, ["책을 못 읽으셨어도 괜찮습니다", "정답은 없습니다. 눈에 먼저 들어온 것을 말해 주세요", "말하기 어려우면 넘겨도 됩니다"].map((t, j, a) => ({ text: t, options: { bullet: true, breakLine: j < a.length - 1 } })), { x: 0.9, y: 1.7, w: 11.5, h: 3.8, fontSize: 32, paraSpaceAfter: 20 });

// 4~6 화가 소개 (도판 칸 비어 있음)
const painters = [
  ["엘 그레코", "1541~1614 · 크레타 출신", ["이탈리아에서 배우고 스페인 톨레도에 정착", "길게 늘어난 인체, 강한 색과 빛", "대표작 〈오르가스 백작의 매장〉"], "〈톨레도 풍경〉", "몸의 비례가 어떻게 느껴지나요?"],
  ["벨라스케스", "1599~1660 · 세비야 출신", ["궁정화가로 펠리페 4세를 오래 그림", "초상화와 공기감, 느슨한 붓질", "대표작 〈시녀들〉"], "〈시녀들〉", "인물은 지금 무엇을 하고 있고, 우리를 어떻게 보나요?"],
  ["고야", "1746~1828 · 아라곤 출신", ["궁정화가로 성공했지만 청력을 잃음", "나폴레옹 전쟁, 판화 〈카프리초스〉", "대표작 〈1808년 5월 3일〉"], "〈1808년 5월 3일〉", "가장 어두운 곳에서 무슨 일이 일어나고 있나요?"]];
painters.forEach((p) => {
  s = pres.addSlide({ masterName: "LIGHT" }); s.addText(p[0], { placeholder: "title" });
  T(s, p[1], { x: 0.6, y: 1.3, w: 6, h: 0.45, fontSize: 22, bold: true, color: C.accent2 });
  T(s, p[2].map((t, j, a) => ({ text: t, options: { bullet: true, breakLine: j < a.length - 1 } })), { x: 0.6, y: 2.0, w: 5.9, h: 2.8, fontSize: 24, paraSpaceAfter: 14 });
  card(s, 0.6, 5.0, 5.9, 1.6, C.text1, "질문-배경");
  T(s, "보면서 말해 보기", { x: 0.9, y: 5.1, w: 5.3, h: 0.35, fontSize: 16, bold: true, color: C.accent1 });
  T(s, p[4], { x: 0.9, y: 5.5, w: 5.3, h: 1.0, fontSize: 22, bold: true, color: C.background1 });
  frame(s, 6.9, 1.35, 5.85, 5.3, "도판 넣는 곳: " + p[3]);
});

// 7 그림 한 장 읽기
s = pres.addSlide({ masterName: "LIGHT" }); s.addText("그림 한 장 천천히 읽기", { placeholder: "title" });
[["2분", "말없이 보기"], ["10분", "보이는 것만 말하기"], ["10분", "빛과 어둠은 어디에 있나?"], ["10분", "한 줄 제목 붙이기"], ["3분", "3분 해설 틀 소개"]].forEach((r, i) => {
  const y = 1.45 + i * 0.95; card(s, 0.6, y, 6.0, 0.8, C.background2, "읽기-" + i);
  T(s, r[0], { x: 0.9, y, w: 1.2, h: 0.8, fontSize: 24, bold: true, color: C.accent2, valign: "middle" });
  T(s, r[1], { x: 2.2, y, w: 4.3, h: 0.8, fontSize: 22, valign: "middle" });
});
frame(s, 6.9, 1.35, 5.85, 5.3, "도판 넣는 곳: 진행자가 고른 그림 한 점");

// 8 게임 규칙
s = pres.addSlide({ masterName: "LIGHT" }); s.addText("화가 구분 게임", { placeholder: "title" });
T(s, ["그림이 15장 나옵니다", "엘 그레코(A), 벨라스케스(B), 고야(C) 중 하나를 고르세요", "이유를 한 줄로 적어도 좋습니다", "한 장당 1분 30초, 맞히면 점수 1점"].map((t, j, a) => ({ text: t, options: { bullet: true, breakLine: j < a.length - 1 } })), { x: 0.9, y: 1.7, w: 11.5, h: 4.0, fontSize: 30, paraSpaceAfter: 18 });

// 9~23 문제
const quiz = [["V", "〈교황 인노켄티우스 10세〉", "B"], ["G", "〈아들을 잡아먹는 사투르누스〉", "C"], ["E", "〈오르가스 백작의 매장〉", "A"], ["V", "〈술꾼들〉(바쿠스의 승리)", "B"], ["G", "〈카를로스 4세의 가족〉", "C"], ["E", "〈다섯 번째 봉인의 개봉〉", "A"], ["G", "〈양산〉", "C"], ["V", "〈브레다의 항복〉", "B"], ["E", "〈라오콘〉", "A"], ["G", "〈카프리초스 43, 이성이 잠들면…〉", "C"], ["V", "〈세비야의 물장수〉", "B"], ["E", "〈추기경 페르난도 니뇨 데 게바라〉", "A"], ["G", "〈웰링턴 공작〉", "C"], ["V", "〈거울을 보는 비너스〉", "B"], ["E", "〈성 마르티누스와 거지〉", "A"]];
quiz.forEach((q, i) => {
  s = pres.addSlide({ masterName: "LIGHT" }); s.addText(`${i + 1}번 · 누구 그림일까요?`, { placeholder: "title" });
  frame(s, 0.6, 1.35, 8.2, 5.3, "도판 넣는 곳: " + q[1]);
  [["A", "엘 그레코"], ["B", "벨라스케스"], ["C", "고야"]].forEach((o, j) => { const y = 1.6 + j * 1.6; card(s, 9.2, y, 3.55, 1.3, C.text1, "보기-" + o[0]); T(s, o[0], { x: 9.45, y, w: 0.8, h: 1.3, fontSize: 44, bold: true, color: C.accent1, valign: "middle" }); T(s, o[1], { x: 10.3, y, w: 2.4, h: 1.3, fontSize: 28, bold: true, color: C.background1, valign: "middle" }); });
  s.addNotes(`정답: ${q[2]}. ${q[1]}`);
});

// 24 정답
const name = { A: "엘 그레코", B: "벨라스케스", C: "고야" };
s = pres.addSlide({ masterName: "LIGHT" }); s.addText("정답", { placeholder: "title" });
quiz.forEach((q, i) => { const col = Math.floor(i / 8), row = i % 8; T(s, [{ text: `${i + 1}  `, options: { bold: true, color: C.accent2 } }, { text: `${name[q[2]]}  `, options: { bold: true } }, { text: q[1], options: { color: C.text2 } }], { x: 0.6 + col * 6.2, y: 1.4 + row * 0.62, w: 6.0, h: 0.55, fontSize: 16, valign: "middle" }); });

// 25 다음
s = pres.addSlide({ masterName: "LIGHT" }); s.addText("2회차 안내", { placeholder: "title" });
T(s, ["12/30 (수) 19:00", "책: 《스페인, 역사와 미술을 보다》", "읽으면서 연도 5개를 메모해 오세요", "관람 티켓과 미션 카드를 받습니다"].map((t, j, a) => ({ text: t, options: { bullet: true, breakLine: j < a.length - 1 } })), { x: 0.9, y: 1.7, w: 11.5, h: 4.0, fontSize: 30, paraSpaceAfter: 18 });
s.addNotes("읽을 범위는 week2_discussion.md 참고. 쪽수는 책을 펴서 확인 후 안내.");

(async () => { await pres.writeFile({ fileName: "week1_screen_raw.pptx" }); await applyTheme("week1_screen_raw.pptx", THEME); console.log("done"); })();
