/* 박사학위논문 심사 의견서.
   포트폴리오 검수 의견(빌드-포트폴리오검수.js)과 같은 흑백 문서 체재를 쓰되,
   공식 문서이므로 종결은 평서체로 둔다. 읽는 사람이 외국인 유학생이라
   개조식 대신 짧은 완결 문장으로 쓴다.
   실행: node scripts/빌드-논문심사의견.js <출력디렉터리>  (docx 모듈 필요) */
const { Document, Packer, Paragraph, TextRun, AlignmentType, BorderStyle,
        LevelFormat, convertInchesToTwip, Table, TableRow, TableCell,
        WidthType } = require("docx");
const fs = require("fs");

const F = "Pretendard", INK = "111111", GRAY = "4A4A4A", LINE = "C8C8C8";
const rule = { bottom: { style: BorderStyle.SINGLE, size: 6, color: LINE, space: 8 } };
const ruleThick = { bottom: { style: BorderStyle.SINGLE, size: 12, color: INK, space: 6 } };

const p = (text, o = {}) => new Paragraph({
  spacing: { before: o.before ?? 0, after: o.after ?? 64, line: o.line ?? 260 },
  border: o.border, numbering: o.numbering, indent: o.indent,
  alignment: o.align,
  children: [new TextRun({ text, font: F, size: o.size ?? 19.5,
                           bold: o.bold, italics: o.italics, color: o.color ?? INK })],
});
/* 장 제목 */
const h = (text, brk) => new Paragraph({
  spacing: { before: brk ? 0 : 200, after: 98, line: 260 }, border: rule,
  pageBreakBefore: !!brk,
  children: [new TextRun({ text, font: F, size: 22, bold: true, color: INK })],
});
/* 항목 제목 — 번호 매긴 단락 안에서 쓰면 줄이 끊기므로 굵은 머리말로 둔다 */
const sub = (text) => p(text, { size: 19.5, bold: true, before: 110, after: 44 });

/* 표 — 머리줄 한 줄과 본문 여러 줄 */
const cell = (text, { bold = false, w } = {}) => new TableCell({
  width: w ? { size: w, type: WidthType.PERCENTAGE } : undefined,
  margins: { top: 60, bottom: 60, left: 110, right: 110 },
  children: [new Paragraph({
    spacing: { before: 0, after: 0, line: 250 },
    children: [new TextRun({ text, font: F, size: 17.5, bold, color: INK })],
  })],
});
const table = (head, rows, widths) => new Table({
  width: { size: 100, type: WidthType.PERCENTAGE },
  borders: {
    top:    { style: BorderStyle.SINGLE, size: 6, color: LINE },
    bottom: { style: BorderStyle.SINGLE, size: 6, color: LINE },
    left:   { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE },
    insideHorizontal: { style: BorderStyle.SINGLE, size: 2, color: "E4E4E4" },
    insideVertical:   { style: BorderStyle.NONE },
  },
  rows: [
    new TableRow({ tableHeader: true,
      children: head.map((t, i) => cell(t, { bold: true, w: widths[i] })) }),
    ...rows.map(r => new TableRow({ children: r.map((t, i) => cell(t, { w: widths[i] })) })),
  ],
});

/* ───────────────────────────── 내용 ───────────────────────────── */

const DOC = {
  file: "박사학위논문_심사의견_황승.docx",
  kicker: "원광대학교 대학원 조형미술학과 · 박사학위논문 심사",
  title: "심사 의견서",
  paper: "중국 전통 주거문화의 역사적 변천에 기초한 현대 공간디자인의 적용 가능성 연구 — 쑤저우 고성 주택을 사례로",
  meta: [
    ["제출자", "황 승(黃勝)"],
    ["지도교수", "안현정"],
    ["분량", "본문 244쪽 · 그림 52점 · 표 30점 · 참고문헌 124편"],
    ["판정", "수정 후 통과"],
  ],

  overall: [
    "본 논문은 박사학위논문으로서의 가치를 지닌다. 다만 그 가치는 새로운 이론을 세운 데 있지 않고, 증거를 다루는 방법을 세운 데 있다. 이 점을 분명히 해 두어야 심사와 수정의 방향이 정해진다.",
    "‘서(序)·합(合)·취(趣)·운(韻)’이라는 네 범주 자체는 중국 원림·민가 연구에서 오래 사용되어 온 개념이므로, 이를 독자적인 이론적 성과로 주장하기는 어렵다. 본 논문의 실질적인 기여는 증거를 역사적 상태·설계안·준공 자료의 세 시점으로 구분하고, 각 판단이 어느 단계까지 입증되는지를 A·B·C 등급으로 명시한 데 있다. 보존·재생 연구에서는 설계 의도가 성과로 바뀌어 서술되는 일이 흔한데, 본 논문은 244쪽에 걸쳐 그 경계를 지켰다. 이는 박사학위에 값하는 연구 태도이자 방법이다.",
    "가장 큰 약점은 분석 도구에 비해 그 도구로 분석한 대상이 적다는 점이다. 분석 단위는 네 개이나 창원 본체와 창원 유슝 호텔이 같은 대지이므로 사실상 세 곳이며, 증거는 16건으로 모두 문헌과 도면에 해당한다. 연구자가 직접 측정하거나 청취한 자료가 없다. 그 결과 표 4-4a의 스무 칸 가운데 A는 여덟 칸, B는 다섯 칸, C는 일곱 칸으로 나타난다. 제목이 약속하는 ‘적용 가능성’과 실제로 입증된 범위 사이에 간격이 있다.",
    "다만 이 간격은 연구의 결함이라기보다 제목과 내용의 불일치에 가깝다. 본 논문이 실제로 수행한 것은 적용 조건을 판단하는 절차를 세우고 네 사례로 시연한 것이다. 부제를 그에 맞게 조정하면 현재의 C등급 항목들은 결함이 아니라 연구가 스스로 그어 놓은 경계가 되며, 논지의 방어가 한결 쉬워진다. 수정을 권한다.",
    "현재 상태로 심사에 임하기에 위험한 요소가 있으나, 그 원인은 내용이 아니라 형식에 있다. 특히 결론 장이 번역 교열을 거치지 않았다. 심사위원이 가장 먼저 읽는 부분에서 인명 오타와 미번역 한자어가 반복되면 집필 경위를 의심받게 된다. 받을 필요가 없는 의심이므로 제출 전에 반드시 정리해야 한다.",
  ],

  merit: [
    "증거의 시점을 역사적 상태·설계안·준공 자료로 구분하여, 설계 의도를 구현 성과로 추정하지 않는 원칙을 전편에 걸쳐 지켰다.",
    "각 판단의 증거 지지 수준을 A·B·C로 등급화하고, 자료가 부족한 항목을 감추지 않고 C로 표기하였다. 연구의 한계를 스스로 드러내는 기술 방식은 학술적 성숙도를 보여준다.",
    "‘서·합·취·운’을 12개 관찰 항목으로 조작적으로 정의하여, 추상적 개념을 자료로 확인할 수 있는 대상으로 전환하였다.",
    "5.1.2에서 2024년 교토 마치야 존속 조사(373곳 추적, 108건 응답)를 근거로 공간의 형태적 유연성이 건축물의 존속을 보장하지 않으며 소유권·상속·보수 비용이 함께 작용함을 지적한 대목은 비교 연구의 논증으로서 설득력이 있다.",
  ],

  content: [
    ["반구조화 인터뷰가 연구 방법으로 선언되었으나 수행되지 않았다.",
     "1.3.5를 「현장 조사 및 반구조화 인터뷰」로 설정하였으나, ‘반구조화’라는 용어는 본문 전체에서 31쪽 한 곳에만 나타난다. 대상자 수, 조사 시기, 동의 절차, 인용 자료, 분석 결과가 한 건도 없으며, 7.3에서는 후속 연구에서 면담을 진행하겠다고 기술하였다. 1.3.6의 신뢰도 검증도 코더 간 일치도나 삼각검증이 보고되지 않았다. 해당 방법을 제외하거나 실제 수행 내역을 제시해야 한다."],
    ["증거 등급표가 결론의 근거 범위를 스스로 제한하고 있다.",
     "표 4-4a에서 ‘공간적 편의성’은 네 사례 중 세 사례가 C등급이고, ‘지역사회 지속성’도 세 사례가 C등급이다. 논문 제목은 ‘적용 가능성’을 제시하므로, 적용 가능성을 무엇으로 입증하였는지에 대한 답변을 준비해야 한다. 제목과 결론의 진술 범위를 입증된 수준에 맞추어 조정하는 것이 바람직하다."],
    ["표본의 수와 성격이 제한적이다.",
     "네 개의 분석 단위 중 창원 본체와 창원 유슝 호텔은 동일 대지에 속하므로 독립 표본으로 보기 어렵다. 또한 네 사례가 모두 보존·전환된 시설이며 실제 거주가 지속되는 주택이 포함되어 있지 않다. 제2장이 가족 윤리와 생활 공간의 구성을 상세히 다루는 데 비해 사례에는 생활의 측면이 반영되지 않아, 이론과 분석 대상 사이에 불일치가 발생한다."],
    ["12개 관찰 항목 체계가 사례 분석에서는 4차원 수준으로만 적용되었다.",
     "표 1-1과 표 4-6에서 12개 항목을 제시하였으나, 증거를 코딩한 표 4-4의 해당 열에는 ‘서·합·취·운’의 네 범주만 기입되어 있다. 16건의 증거가 12개 항목 중 어디에 대응하는지 확인할 수 없어, 체계를 구축한 의미가 사례 분석에서 살아나지 않는다. 표 4-4에 항목 번호 열을 추가하면 해결된다."],
    ["한국어 선행연구의 인용이 현저히 부족하다.",
     "참고문헌 124편의 구성은 중국어 93편, 영문 30편, 한국어 1편이며, 유일한 한국어 문헌도 한옥의 공간 구조가 아니라 서촌의 젠트리피케이션을 다룬 연구이다. 5.1.2에서 한국 한옥을 세 비교 대상 중 하나로 설정하면서 그 논거를 익선동에 관한 영문 논문 한 편에 의존하고 있다. 한옥의 마당·대청·온돌 구성에 관한 국내 연구를 보강해야 한다. 일본어 문헌도 1편에 그친다."],
  ],

  /* 형식 */
  tocRows: [
    ["2.1 동양 주거 공간의 이론적 기초", "38", "43"],
    ["3.1 주요 시대의 공간적 변화", "85", "94"],
    ["4.1 변화의 동인 및 메커니즘", "127", "140"],
    ["5.1 유사 문화권 내 주거 유형 비교", "170", "190"],
    ["6.2 다양한 갱신 유형에 따른 디자인 적용", "197", "223"],
    ["7.1 주요 연구 결론 및 이론적 기여", "207", "237"],
    ["참고 문헌", "214", "245"],
  ],
  termRows: [
    ["소주 / 쑤저우", "본문 118쪽 / 22쪽. 논문 제목은 ‘쑤저우’, 본문 대부분은 ‘소주’"],
    ["장태염 / 장태엽", "章太炎의 인명 오표기. 결론을 포함한 8쪽이 ‘장태엽’"],
    ["유슝 호텔 / 유웅 호텔", "暢園有熊酒店의 두 가지 표기. 각각 8쪽과 9쪽"],
    ["디자인 / 설계", "본문 122쪽 / 42쪽. 목차와 본문에서 서로 다르게 쓰임"],
    ["고택 / 고거", "章太炎故居의 두 가지 표기. 33쪽 / 13쪽"],
    ["2열 5진 / 양로오진 / 2로 5진", "兩路五進의 세 가지 표기"],
    ["暢園 / 畅园, 韻 / 韵", "번체와 간체의 혼용. 각각 33쪽 / 17쪽, 79쪽 / 13쪽"],
  ],
  transRows: [
    ["설계 트랜슬레이션", "설계 변환", "영어 음차가 그대로 사용됨"],
    ["구조 상용성", "구조 호환성", "相容性의 오역. ‘상용성’은 다른 뜻으로 읽힌다"],
    ["증거 검교", "증거 검증 · 대조", "检校의 미번역"],
    ["폐루프", "순환 체계", "闭环의 미번역"],
    ["사적성", "사생활 · 사적 영역", "私密性의 미번역"],
    ["회색공간", "전이 공간", "灰空间의 미번역"],
    ["교토 정가", "교토 마치야", "町家. 앞 장에서는 ‘마치야’로 표기함"],
    ["수망 가로", "수로망과 가로", "水网의 미번역"],
  ],

  formatNotes: [
    ["목차와 본문의 절 제목이 일치하지 않는다.",
     "3.2는 목차가 「현대 건축 유형과 재료 및 형태적 특징」이나 본문은 「주거 유형 및 4차원 공간 관계의 비교」로 서로 다른 제목이다. 4.3.5, 6.3, 6.3.1~6.3.3, 7.1~7.3도 같으며, 제7장의 제목은 목차가 「결론 및 향후 전망」, 본문이 「결론 및 전망」이다. 또한 6.2.4의 제목이 6.3의 제목과 동일하다."],
    ["결론 장과 그 앞 일부가 번역 교열을 거치지 않았다.",
     "본문 231~243쪽, 그리고 183~184쪽과 214~216쪽에서 문체와 표기가 앞 장과 달라진다. 가운뎃점이 ‘·’에서 ‘・’로 바뀐 곳이 14쪽이며, 아래 표의 미번역 한자어가 집중되어 있다. 제7장 전체가 이 구간에 해당한다."],
    ["도판의 출처가 표기되어 있지 않다.",
     "그림 52점 가운데 출처가 기재된 것은 1점뿐이다. 역사 평면도, 『평강도(平江圖)』, 창원 현황 조사 기록, 준공 사진, 설계사무소 공개 자료가 모두 출처 없이 수록되었다. 저작권의 문제일 뿐 아니라, 증거에 기반한 연구에서 증거의 출처를 확인할 수 없게 만드는 결함이다. 전수 보완이 필요하다."],
    ["번호 체계에 누락과 중복이 있다.",
     "[그림 6-2]와 <표 3-5>가 본문에 없다(표 목차에는 <표 3-5>가 기재되어 있다). 표 목차에 번호가 비어 있는 <표 2->가 있다. [그림 2-7]과 [그림 2-12]의 캡션이 동일하다. 표 4-4, 4-4a, 4-4b의 번호 부여 방식도 다른 표와 일치하지 않는다."],
    ["그 밖의 오류.",
     "7.1에서 이론적 기여를 “세 가지 측면”이라고 기술한 뒤 넷째 항목까지 서술하였다. 각 장의 첫 쪽에 「1Ⅰ. 서론」처럼 숫자가 중복되어 출력된다. 본문 5쪽에 ‘수주 고성’(소주의 오기), 194쪽에 ‘문洞’(한자 혼입)이 있다."],
  ],

  priority1: [
    "1.3.5의 반구조화 인터뷰를 연구 방법에서 제외할지, 실제로 수행하여 결과를 제시할지 결정한다. 1.3.6의 신뢰도 검증도 함께 정리한다.",
    "한옥의 공간 구성에 관한 국내 선행연구를 보강한다. 제5장의 비교가 성립하려면 최소한의 한국어 문헌 기반이 필요하다.",
    "그림 52점의 출처를 전수 표기한다. 역사 도면과 설계사무소 공개 자료는 이용 범위도 함께 확인한다.",
  ],
  priority2: [
    "제7장과 6.3, 4.3.5~4.3.6의 번역을 교열한다. 특히 ‘장태엽’을 ‘장태염’으로 바로잡는다.",
    "목차의 쪽번호와 절 제목을 본문과 일치시킨다. 표 목차와 그림 목차도 같다.",
    "용어와 표기를 통일한다. 앞의 5항 표를 기준으로 전체를 일괄 수정한다.",
  ],
  priority3: [
    "표 4-4에 12개 관찰 항목 번호 열을 추가하여, 16건의 증거가 어느 항목에 대응하는지 드러낸다.",
    "제목과 결론의 진술 범위를 입증된 수준에 맞추어 조정한다. ‘적용 가능성’보다 ‘적용 조건과 증거 기반 판단 경로’에 가까운 표현을 검토한다.",
  ],

  questions: [
    "반구조화 인터뷰를 방법에 포함하였으나 수행 결과가 없다. 제외할 것인지 보완하여 수행할 것인지 밝히기 바란다.",
    "표 4-4a에서 C등급이 일곱 칸이다. 본 논문이 입증한 ‘적용 가능성’의 구체적인 내용은 무엇인가.",
    "12개 항목을 설정하였으나 사례 코딩은 4개 차원 수준에서 이루어졌다. 12개 항목은 어떤 역할을 하는가.",
    "네 개의 분석 단위 중 둘이 동일 대지에 속한다. 이를 유형 간 비교로 볼 수 있는 근거는 무엇인가.",
    "한국 한옥을 주요 비교 대상으로 설정하면서 국내 선행연구를 한 편만 인용한 이유는 무엇인가.",
    "‘공간 유전자’를 비유적 개념이라고 규정하였다. 이 비유를 제외하고도 본 논문의 논지가 성립하는가.",
  ],
};

/* ───────────────────────────── 조판 ───────────────────────────── */

function build(d) {
  const C = [];
  C.push(p(d.kicker, { size: 16, color: GRAY, after: 58 }));
  C.push(p(d.title, { size: 32, bold: true, after: 78 }));
  C.push(p(d.paper, { size: 18.5, color: GRAY, after: 96, line: 258, border: ruleThick }));

  d.meta.forEach(([k, v], i) =>
    C.push(p(k + "    " + v, { size: 18, color: k === "판정" ? INK : GRAY,
                               bold: k === "판정", after: i === d.meta.length - 1 ? 40 : 30 })));

  C.push(h("1. 종합 의견"));
  d.overall.forEach(t => C.push(p(t, { after: 76 })));

  C.push(h("2. 논문의 기여"));
  d.merit.forEach(t => C.push(p(t, { numbering: { reference: "b", level: 0 }, after: 58 })));

  C.push(h("3. 내용에 관한 지적"));
  d.content.forEach(([t, b], i) => {
    C.push(p(`${i + 1}. ${t}`, { bold: true, before: 110, after: 44 }));
    C.push(p(b, { indent: { left: convertInchesToTwip(0.21) }, after: 60 }));
  });

  C.push(h("4. 형식에 관한 지적"));
  C.push(p("1. 목차의 쪽번호가 본문과 일치하지 않는다.", { bold: true, before: 60, after: 44 }));
  C.push(p("최대 31쪽의 차이가 있다. 아래는 주요 항목의 대조이며, 표 목차와 그림 목차도 같은 상태이다(예: 표 1-1은 목차 42쪽, 본문 38쪽).",
           { indent: { left: convertInchesToTwip(0.21) }, after: 66 }));
  C.push(table(["항목", "목차 표기", "본문 실제"], d.tocRows, [56, 22, 22]));
  C.push(p("", { after: 60, size: 10 }));

  d.formatNotes.forEach(([t, b], i) => {
    C.push(p(`${i + 2}. ${t}`, { bold: true, before: 110, after: 44 }));
    C.push(p(b, { indent: { left: convertInchesToTwip(0.21) }, after: 60 }));
    if (i === 1) {   /* 번역 교열 항목 뒤에 미번역어 표를 붙인다 */
      C.push(table(["현재 표기", "수정안", "비고"], d.transRows, [26, 26, 48]));
      C.push(p("", { after: 56, size: 10 }));
    }
  });

  C.push(h("5. 용어와 표기의 통일"));
  C.push(p("같은 대상이 두세 가지로 표기된 곳이 있다. 전체를 일괄 수정해야 한다.", { after: 66 }));
  C.push(table(["항목", "현황"], d.termRows, [34, 66]));
  C.push(p("", { after: 60, size: 10 }));

  C.push(h("6. 수정 요구 사항"));
  C.push(sub("1순위 — 심사 통과를 위해 반드시 보완할 것"));
  d.priority1.forEach(t => C.push(p(t, { numbering: { reference: "q", level: 0 }, after: 54 })));
  C.push(sub("2순위 — 제출 전 정리할 것"));
  d.priority2.forEach(t => C.push(p(t, { numbering: { reference: "r", level: 0 }, after: 54 })));
  C.push(sub("3순위 — 논지를 강화하기 위해 권고할 것"));
  d.priority3.forEach(t => C.push(p(t, { numbering: { reference: "s", level: 0 }, after: 54 })));
  C.push(p("1순위의 세 가지 외에는 모두 기계적인 정리 작업이며, 집중하면 짧은 기간에 끝낼 수 있다.",
           { before: 80, after: 40 }));

  C.push(h("7. 심사 질의", true));
  d.questions.forEach(t => C.push(p(t, { numbering: { reference: "t", level: 0 }, after: 54 })));

  const dec = (ref) => ({
    reference: ref,
    levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.START,
      style: { paragraph: { indent: { left: convertInchesToTwip(0.34),
                                      hanging: convertInchesToTwip(0.34) } } } }],
  });
  return new Document({
    creator: "MIN.D", title: "박사학위논문 심사 의견서",
    numbering: { config: [
      dec("q"), dec("r"), dec("s"), dec("t"),
      { reference: "b", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•",
        alignment: AlignmentType.START,
        style: { paragraph: { indent: { left: convertInchesToTwip(0.30),
                                        hanging: convertInchesToTwip(0.20) } } } }] },
    ] },
    styles: { default: { document: { run: { font: F, size: 19.5, color: INK } } } },
    sections: [{
      properties: { page: { margin: { top: 1060, right: 1080, bottom: 1000, left: 1080 } } },
      children: C,
    }],
  });
}

(async () => {
  const outDir = process.argv[2];
  fs.writeFileSync(outDir + "/" + DOC.file, await Packer.toBuffer(build(DOC)));
  console.log("생성:", DOC.file);
})();
