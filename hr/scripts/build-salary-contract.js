// 연봉계약서 — 값을 채워 한 부를 만든다.
//
// 개인정보가 저장소에 남지 않도록 이름·연봉은 모두 인자로 받는다.
// 만들어진 파일은 커밋하지 않는다. 서명본은 회사 공유 드라이브의
// 인력관리 폴더에 두고 근로기준법 제42조에 따라 3년간 보존한다.
//
//   node build-salary-contract.js \
//     --name 홍길동 --hired 2026-01-12 --title "UI·UX 디자이너" \
//     --from 2027-02-01 --to 2028-01-31 \
//     --old 32000000 --new 33600000 --meal 200000 \
//     --grade "해당 없음" --note trial --out /tmp/연봉계약서.docx
//
//   --grade  평가 등급. 생략하면 "—"
//   --note   trial 이면 2026년 시범운영 특례(운영기준 제6항) 주석을 단다
const d = require('docx');
const fs = require('fs');
const { Document, Packer, Paragraph, TextRun, AlignmentType, Table, TableRow,
        TableCell, WidthType, ShadingType, BorderStyle, HeightRule } = d;

const CO = {
  name: '마인드(MIN.D)', ceo: '최 민 숙',
  addr: '서울시 양천구 목동동로 293 현대 41타워 1314호',
};
const FONT = '맑은 고딕';
const INK='14161B', GRAY='6B7280', LINE='D4D6DB', SURF='F4F5F7', ACC='C2410C';
const thin = { style: BorderStyle.SINGLE, size: 4, color: LINE };
const med  = { style: BorderStyle.SINGLE, size: 8, color: INK };

const T = (t,o={}) => new TextRun({ text:t, font:FONT, color:o.color||INK,
  size:o.size||20, bold:!!o.bold });
const P_ = (t,o={}) => new Paragraph({ spacing:{ after:o.after??100, line:288, before:o.before||0 },
  alignment:o.align||AlignmentType.LEFT, children:[T(t,o)] });
const hang = t => new Paragraph({ spacing:{after:70,line:288}, indent:{left:200,hanging:200}, children:[T(t)] });
const gap  = n => new Paragraph({ spacing:{after:n||140}, children:[T('')] });
const h2   = t => new Paragraph({ spacing:{before:340,after:130}, keepNext:true,
  border:{ bottom:{...med, space:7} }, children:[T(t,{bold:true,size:22})] });

function table(head, rows, widths, rowHeight) {
  const cell=(text,w,opt={})=>new TableCell({
    width:{size:w,type:WidthType.DXA},
    shading: opt.head?{type:ShadingType.CLEAR,fill:SURF,color:'auto'}:undefined,
    margins:{top:95,bottom:95,left:130,right:130},
    children: String(text).split('\n').map(line => new Paragraph({
      alignment:(opt.center && String(text).length<=22)?AlignmentType.CENTER:AlignmentType.LEFT,
      spacing:{line:264}, children:[T(line,{bold:!!opt.head,size:19})]})),
  });
  return new Table({
    width:{size:widths.reduce((a,b)=>a+b,0),type:WidthType.DXA}, columnWidths:widths,
    borders:{ top:med, bottom:med, left:{style:BorderStyle.NONE,size:0,color:'FFFFFF'},
      right:{style:BorderStyle.NONE,size:0,color:'FFFFFF'},
      insideHorizontal:thin, insideVertical:{style:BorderStyle.NONE,size:0,color:'FFFFFF'} },
    rows:[ new TableRow({tableHeader:true, children:head.map((h,i)=>cell(h,widths[i],{head:true,center:i>0}))}),
      ...rows.map(r=>new TableRow({
        height: rowHeight ? {value:rowHeight, rule:HeightRule.ATLEAST} : undefined,
        children:r.map((c,i)=>cell(c,widths[i],{center:i>0}))})) ],
  });
}
function signRow(labelA, nameA, labelB, nameB) {
  const W=[1500,2600,1500,2600];
  return new Table({
    width:{size:8200,type:WidthType.DXA}, columnWidths:W,
    borders:Object.fromEntries(['top','bottom','left','right','insideHorizontal','insideVertical']
      .map(k=>[k,{style:BorderStyle.NONE,size:0,color:'FFFFFF'}])),
    rows:[ new TableRow({ children:[labelA,nameA,labelB,nameB].map((t,i)=>new TableCell({
      width:{size:W[i],type:WidthType.DXA},
      margins:{top:260,bottom:120,left:0,right:130},
      borders: i%2===1 ? {bottom:{style:BorderStyle.SINGLE,size:4,color:LINE}} : undefined,
      // 셀 안에서 줄을 나누려면 문단 자체를 나눠야 한다. <w:t> 안의 개행은 렌더되지 않는다.
      children:String(t).split('\n').map(line => new Paragraph({
        spacing:{line:264},
        children:[T(line,{size:20,bold:i%2===0,color:i%2===0?GRAY:INK})]}))})) }) ],
  });
}

// ── 인자 ───────────────────────────────────────────────────
const A = {};
for (let i = 2; i < process.argv.length; i += 2) {
  A[process.argv[i].replace(/^--/, '')] = process.argv[i + 1];
}
for (const k of ['name','hired','title','from','to','old','new','out']) {
  if (!A[k]) { console.error(`필수 인자가 없습니다: --${k}`); process.exit(1); }
}
const oldY = Number(A.old), newY = Number(A.new);
const meal = Number(A.meal || 0);
if (!Number.isFinite(oldY) || !Number.isFinite(newY)) {
  console.error('--old / --new 는 숫자여야 합니다.'); process.exit(1);
}
if (newY < oldY) {
  // 취업규칙 제34조제5항 — 동결이 하한이다.
  console.error('조정 연봉이 종전보다 낮습니다. 연봉은 근로자 동의 없이 낮출 수 없습니다.');
  process.exit(1);
}
const won  = n => n.toLocaleString('en-US');
const diff = n => (n === 0 ? '—' : '+' + won(n));
const oldM = Math.round(oldY / 12), newM = Math.round(newY / 12);
const rate = oldY === 0 ? 0 : ((newY - oldY) / oldY) * 100;
const ymd  = s => { const [y,m,dd] = s.split('-'); return `${y}년 ${+m}월 ${+dd}일`; };

// ── 본문 ───────────────────────────────────────────────────
const e = [];
e.push(
  P_(CO.name, {size:19, color:GRAY, after:60}),
  new Paragraph({ spacing:{after:60}, children:[T('연 봉 계 약 서', {size:32, bold:true})] }),
  new Paragraph({ spacing:{after:300}, border:{bottom:{...med, space:8}}, children:[T('')] }),
  gap(60),
  hang(CO.name + '(이하 "사업주")와 아래 근로자(이하 "근로자")는 취업규칙 제34조에 따라 다음과 같이 연봉을 정한다.'),
  gap(200),
  table(['구분','내용'], [
    ['성명', A.name],
    ['입사일', ymd(A.hired)],
    ['직위 / 직무', A.title],
    ['고용형태', '정규사원 — 기간의 정함이 없는 근로계약'],
    ['연봉 적용기간', `${ymd(A.from)}  ~  ${ymd(A.to)}  (12개월)`],
  ], [1800,6400]));

const rows = [
  ['연봉 (원)', won(oldY), won(newY), diff(newY - oldY)],
  ['월 지급액 (원)', won(oldM), won(newM), diff(newM - oldM)],
];
if (meal > 0) {
  rows.push(['   기본급', won(oldM - meal), won(newM - meal), diff((newM - meal) - (oldM - meal))]);
  rows.push(['   식대 (비과세)', won(meal), won(meal), '—']);
}
rows.push(['인상률 (%)', '—', rate.toFixed(1), '—']);
rows.push(['평가 등급', '—', A.grade || '—', '—']);

e.push(h2('제1조 (연봉액)'),
  table(['구분','종전','조정','증감'], rows, [2000,2100,2100,2000], 460));
if (A.note === 'trial') {
  e.push(gap(120),
    P_('※ 2026년 조정은 연봉조정 운영기준 제6항의 특례에 따라 평가 등급을 인상률에 연동하지 아니하였다. '
     + '인상률은 회사의 경영 상황과 동종 업계의 보수 수준을 고려하여 정하였다.',
       {size:19, color:GRAY}));
}
e.push(gap(150),
  hang('① 연봉액은 12로 나누어 매월 균등하게 지급하며, 지급일은 당월 말일로 한다. 지급일이 휴일인 경우에는 그 전일에 지급한다.'),
  hang('② 월 지급액은 기본급과 식대로 구성한다. 식대는 「소득세법」이 정한 한도까지 비과세로 처리한다.'),
  hang('③ 연봉액에는 연장근로·야간근로 및 휴일근로에 대한 임금이 포함되어 있지 아니하다. 이 계약은 포괄임금 약정이 아니다.'),
  hang('④ 연장근로·야간근로에 대하여는 통상임금의 100분의 50을, 휴일근로에 대하여는 8시간 이내는 100분의 50을, 8시간을 초과한 시간은 100분의 100을 가산하여 그 사유가 발생한 달의 다음 달 지급일에 지급한다. (취업규칙 제21조)'),
  hang('⑤ 연장근로·야간근로 및 휴일근로는 사전에 회사의 승인을 받아 한다. 승인된 근로에 한하여 제4항의 가산임금 또는 이를 갈음하는 보상휴가가 발생한다. 다만 회사가 업무상 필요에 따라 지시하였거나 사원이 그 시간에 근로하고 있음을 알면서도 제지하지 아니한 경우에는 승인한 것으로 본다. (취업규칙 제21조제15항·제16항)'),
  hang('⑥ 통상임금은 월 통상임금을 월 소정근로시간 209시간으로 나누어 산정한다.'));

e.push(h2('제2조 (적용기간)'),
  hang('① 이 계약에 따른 연봉은 제1조의 연봉 적용기간 동안 적용한다.'),
  hang('② 적용기간이 끝난 후 새로운 연봉계약이 체결되지 아니한 경우에는 종전 연봉을 계속 적용한다.'),
  hang('③ 이 계약은 연봉액을 정하는 것이며 근로계약의 기간을 정하는 것이 아니다. 근로자의 고용은 기간의 정함이 없으며, 이 계약의 적용기간이 끝나더라도 그대로 유지된다.'));

e.push(h2('제3조 (그 밖의 사항)'),
  hang('① 이 계약에서 정하지 아니한 사항은 근로계약서와 취업규칙 및 노동관계법령에 따른다.'),
  hang('② 취업규칙에서 정한 기준에 미달하는 부분은 취업규칙에 따르고, 이 계약이 취업규칙보다 근로자에게 유리한 경우에는 이 계약에 따른다.'),
  hang('③ 퇴직급여는 이 계약의 연봉에 포함되지 아니한다. 회사는 「근로자퇴직급여 보장법」 제23조의2에 따른 중소기업퇴직연금기금제도(푸른씨앗)에 가입자의 연간 임금총액의 12분의 1 이상에 해당하는 부담금을 납입하며, 연간 임금총액에는 제1조제2항의 식대를 포함한다. (취업규칙 제40조)'),
  hang('④ 연봉은 근로자의 동의 없이 낮추지 아니한다. (취업규칙 제34조제5항)'));

e.push(gap(320),
  P_('이 계약서는 2통을 작성하여 사업주와 근로자가 각각 1통씩 보관한다.', {after:360}),
  P_('        년        월        일', {align:AlignmentType.CENTER, after:0}),
  signRow('사 업 주', CO.name + '\n대표  ' + CO.ceo, '근 로 자', A.name),
  new Paragraph({ alignment:AlignmentType.RIGHT, children:[T('(각 서명 또는 인)', {size:18, color:GRAY})] }));

const doc = new Document({
  styles:{ default:{ document:{ run:{ font:FONT, size:20, color:INK } } } },
  sections:[{ properties:{ page:{ margin:{ top:1100, right:1000, bottom:1100, left:1000 } } },
              children:e }],
});
Packer.toBuffer(doc).then(b => {
  fs.writeFileSync(A.out, b);
  console.log(`OK ${A.out} ${b.length} bytes`);
  console.log(`   ${A.name} · ${won(oldY)} → ${won(newY)} (+${rate.toFixed(1)}%) · 월 ${won(newM)}`);
});
