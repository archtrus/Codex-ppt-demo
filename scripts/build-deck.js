const fs = require("fs");
const path = require("path");
const PptxGenJS = require("pptxgenjs");

const pptx = new PptxGenJS();
pptx.layout = "LAYOUT_WIDE";
pptx.author = "Codex";
pptx.company = "AI Automation Consulting";
pptx.subject = "Women's bag online shopping mall AI automation consulting proposal";
pptx.title = "여성용 가방 쇼핑몰 AI 자동화 컨설팅 제안서";
pptx.lang = "ko-KR";
pptx.theme = {
  headFontFace: "Malgun Gothic",
  bodyFontFace: "Malgun Gothic",
  lang: "ko-KR",
};
pptx.defineLayout({ name: "WIDE", width: 13.333, height: 7.5 });
pptx.layout = "WIDE";

const ROOT = path.resolve(__dirname, "..");
const OUT = path.join(ROOT, "output");
const ASSETS = path.join(ROOT, "assets");
fs.mkdirSync(OUT, { recursive: true });

const C = {
  cream: "F2F0EB",
  ivory: "EDEBE9",
  white: "FFFFFF",
  green: "1E3932",
  accent: "00754A",
  gold: "CBA258",
  text: "1F2522",
  muted: "5C635F",
  paleGreen: "D4E9E2",
  softLine: "DAD7D0",
  red: "C82014",
};

const W = 13.333;
const H = 7.5;
const M = 0.55;

function img(name) {
  return path.join(ASSETS, name);
}

function addBg(slide, color = C.cream) {
  slide.background = { color };
}

function addPageNo(slide, n, dark = false) {
  slide.addText(String(n).padStart(2, "0"), {
    x: 12.15,
    y: 7.05,
    w: 0.6,
    h: 0.18,
    fontFace: "Arial",
    fontSize: 7,
    color: dark ? "FFFFFF" : C.muted,
    margin: 0,
    align: "right",
    transparency: dark ? 15 : 5,
  });
}

function title(slide, t, sub, opts = {}) {
  const dark = opts.dark || false;
  slide.addText(t, {
    x: M,
    y: 0.43,
    w: opts.w || 8.9,
    h: 0.44,
    fontFace: "Malgun Gothic",
    fontSize: opts.size || 21,
    bold: true,
    color: dark ? C.white : C.green,
    margin: 0,
    breakLine: false,
    fit: "shrink",
  });
  if (sub) {
    slide.addText(sub, {
      x: M,
      y: 0.94,
      w: opts.subW || 9.2,
      h: 0.34,
      fontFace: "Malgun Gothic",
      fontSize: 9,
      color: dark ? "DDE8E3" : C.muted,
      margin: 0,
      fit: "shrink",
    });
  }
}

function footnote(slide, text, dark = false) {
  slide.addText(text, {
    x: M,
    y: 7.08,
    w: 10.7,
    h: 0.18,
    fontFace: "Malgun Gothic",
    fontSize: 6.2,
    color: dark ? "DDE8E3" : C.muted,
    margin: 0,
    transparency: dark ? 10 : 0,
    fit: "shrink",
  });
}

function card(slide, x, y, w, h, opts = {}) {
  slide.addShape(pptx.ShapeType.roundRect, {
    x,
    y,
    w,
    h,
    rectRadius: 0.08,
    fill: { color: opts.fill || C.white, transparency: opts.transparency || 0 },
    line: { color: opts.line || C.softLine, transparency: opts.lineTransparency || 0, width: opts.lineWidth || 0.6 },
    shadow: opts.shadow === false ? undefined : { type: "outer", color: "000000", opacity: 0.08, blur: 1, angle: 45, distance: 1 },
  });
}

function pill(slide, text, x, y, w, color = C.accent) {
  slide.addShape(pptx.ShapeType.roundRect, {
    x,
    y,
    w,
    h: 0.36,
    rectRadius: 0.16,
    fill: { color },
    line: { color, transparency: 100 },
  });
  slide.addText(text, {
    x: x + 0.14,
    y: y + 0.075,
    w: w - 0.28,
    h: 0.18,
    fontFace: "Malgun Gothic",
    fontSize: 7.5,
    bold: true,
    color: C.white,
    align: "center",
    margin: 0,
    fit: "shrink",
  });
}

function bulletList(slide, items, x, y, w, opts = {}) {
  const gap = opts.gap || 0.48;
  items.forEach((item, i) => {
    const yy = y + i * gap;
    slide.addShape(pptx.ShapeType.ellipse, {
      x,
      y: yy + 0.075,
      w: 0.11,
      h: 0.11,
      fill: { color: opts.dot || C.accent },
      line: { color: opts.dot || C.accent },
    });
    slide.addText(item, {
      x: x + 0.24,
      y: yy,
      w,
      h: 0.28,
      fontFace: "Malgun Gothic",
      fontSize: opts.size || 11,
      color: opts.color || C.text,
      margin: 0,
      fit: "shrink",
      breakLine: false,
    });
  });
}

function sectionLabel(slide, label, x, y, dark = false) {
  slide.addText(label, {
    x,
    y,
    w: 1.65,
    h: 0.16,
    fontFace: "Arial",
    fontSize: 6.5,
    bold: true,
    color: dark ? C.gold : C.accent,
    charSpace: 0.7,
    margin: 0,
  });
}

function smallCaption(slide, txt, x, y, w, dark = false) {
  slide.addText(txt, {
    x,
    y,
    w,
    h: 0.28,
    fontFace: "Malgun Gothic",
    fontSize: 7.2,
    color: dark ? "DDE8E3" : C.muted,
    margin: 0,
    fit: "shrink",
  });
}

function addImageCover(slide, file, x, y, w, h, transparency = 0) {
  slide.addImage({ path: file, x, y, w, h, transparency });
}

function addSourceTag(slide, text, x, y, w, dark = false) {
  slide.addShape(pptx.ShapeType.roundRect, {
    x,
    y,
    w,
    h: 0.34,
    rectRadius: 0.08,
    fill: { color: dark ? "2B5148" : "F7F5F1", transparency: dark ? 10 : 0 },
    line: { color: dark ? "4E6A61" : C.softLine, width: 0.5 },
  });
  slide.addText(text, {
    x: x + 0.1,
    y: y + 0.08,
    w: w - 0.2,
    h: 0.14,
    fontFace: "Malgun Gothic",
    fontSize: 6.3,
    color: dark ? "EAF1EE" : C.muted,
    margin: 0,
    fit: "shrink",
  });
}

// 1. Cover
{
  const s = pptx.addSlide();
  addBg(s, C.cream);
  addImageCover(s, img("cover-hero.png"), 0, 0, W, H);
  s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: W, h: H, fill: { color: C.cream, transparency: 14 }, line: { transparency: 100 } });
  s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 6.25, h: H, fill: { color: C.cream, transparency: 0 }, line: { transparency: 100 } });
  sectionLabel(s, "AI AUTOMATION PROPOSAL", 0.62, 0.72);
  s.addText("여성용 가방 쇼핑몰을 위한\nAI 자동화 컨설팅 제안서", {
    x: 0.62,
    y: 1.22,
    w: 5.15,
    h: 1.35,
    fontFace: "Malgun Gothic",
    fontSize: 28,
    bold: true,
    color: C.green,
    margin: 0,
    fit: "shrink",
    breakLine: false,
  });
  s.addShape(pptx.ShapeType.line, { x: 0.62, y: 2.88, w: 0.86, h: 0, line: { color: C.gold, width: 2 } });
  s.addText("반복 업무가 굴러가는 구조를 만드는\n4주 실행 제안", {
    x: 0.62,
    y: 3.16,
    w: 4.7,
    h: 0.58,
    fontFace: "Malgun Gothic",
    fontSize: 14,
    color: C.text,
    margin: 0,
    breakLine: false,
  });
  pill(s, "진단 → 설계 → 구축 → 정착", 0.62, 4.18, 2.35, C.accent);
  s.addText("가상 고객사 | 한국 SMB 온라인 쇼핑몰", {
    x: 0.62,
    y: 6.72,
    w: 4.5,
    h: 0.22,
    fontFace: "Malgun Gothic",
    fontSize: 8,
    color: C.muted,
    margin: 0,
  });
  addPageNo(s, 1);
}

// 2. Summary
{
  const s = pptx.addSlide();
  addBg(s, C.cream);
  title(s, "제안 요약", "상품, 고객응대, 운영 업무를 먼저 자동화해 대표의 시간을 회수합니다.");
  const problems = [
    ["상품", "상세페이지·소재 설명·스타일링 문구를 매번 새로 씁니다."],
    ["고객응대", "배송, 교환, 착용감 문의가 채널별로 쌓입니다."],
    ["운영", "주문, 반품, 리뷰, 재고 신호를 대표가 직접 정리합니다."],
  ];
  const sols = [
    ["초안 자동화", "상품 사진과 기본 정보로 상세·SNS 문구 초안을 만듭니다."],
    ["응대 보조", "문의 유형을 나누고 답변 초안을 먼저 준비합니다."],
    ["운영 리포트", "반품 사유와 리뷰를 묶어 주간 개선 과제를 뽑습니다."],
  ];
  s.addText("현재 병목", { x: 0.75, y: 1.65, w: 2.2, h: 0.3, fontSize: 13, bold: true, color: C.green, fontFace: "Malgun Gothic", margin: 0 });
  s.addText("4주 자동화 구조", { x: 7.2, y: 1.65, w: 2.5, h: 0.3, fontSize: 13, bold: true, color: C.green, fontFace: "Malgun Gothic", margin: 0 });
  problems.forEach((p, i) => {
    const y = 2.1 + i * 1.16;
    card(s, 0.75, y, 4.7, 0.83);
    pill(s, p[0], 1.0, y + 0.22, 0.8, C.green);
    s.addText(p[1], { x: 2.0, y: y + 0.21, w: 3.1, h: 0.28, fontSize: 9.2, fontFace: "Malgun Gothic", color: C.text, margin: 0, fit: "shrink" });
    s.addText("→", { x: 5.78, y: y + 0.2, w: 0.4, h: 0.28, fontSize: 18, fontFace: "Arial", color: C.gold, margin: 0 });
    card(s, 6.55, y, 5.35, 0.83);
    pill(s, sols[i][0], 6.82, y + 0.22, 1.25, C.accent);
    s.addText(sols[i][1], { x: 8.28, y: y + 0.21, w: 3.25, h: 0.28, fontSize: 9.2, fontFace: "Malgun Gothic", color: C.text, margin: 0, fit: "shrink" });
  });
  s.addShape(pptx.ShapeType.roundRect, { x: 1.65, y: 6.18, w: 10.0, h: 0.58, rectRadius: 0.1, fill: { color: C.green }, line: { color: C.green } });
  s.addText("핵심: AI 도구 하나를 더 사는 게 아니라, 반복 업무가 굴러가는 구조를 만듭니다.", {
    x: 1.95, y: 6.36, w: 9.4, h: 0.2, fontSize: 10.5, bold: true, color: C.white, fontFace: "Malgun Gothic", margin: 0, align: "center", fit: "shrink",
  });
  addPageNo(s, 2);
}

// 3. Market pressure
{
  const s = pptx.addSlide();
  addBg(s, C.white);
  title(s, "시장 변화와 압박", "고객 기대는 높아졌고, 작은 쇼핑몰도 빠른 운영 체계가 필요합니다.");
  const stats = [
    ["21.2조원", "2024년 12월 국내 온라인쇼핑 거래액"],
    ["16.2조원", "같은 달 모바일쇼핑 거래액"],
    ["41%", "무료 반품 제공 쇼핑몰에서만 구매한다는 글로벌 응답"],
  ];
  stats.forEach((st, i) => {
    const x = 0.75 + i * 4.15;
    card(s, x, 1.75, 3.55, 1.55, { fill: i === 2 ? "FAF6EE" : "F7F5F1" });
    s.addText(st[0], { x: x + 0.26, y: 2.05, w: 3.0, h: 0.44, fontSize: 25, bold: true, color: i === 2 ? C.gold : C.green, fontFace: "Malgun Gothic", margin: 0, align: "center", fit: "shrink" });
    s.addText(st[1], { x: x + 0.34, y: 2.68, w: 2.85, h: 0.24, fontSize: 8.2, color: C.muted, fontFace: "Malgun Gothic", margin: 0, align: "center", fit: "shrink" });
  });
  card(s, 0.82, 4.0, 5.65, 1.55, { fill: C.cream });
  s.addText("운영 압박", { x: 1.1, y: 4.28, w: 1.4, h: 0.22, fontSize: 12, bold: true, color: C.green, fontFace: "Malgun Gothic", margin: 0 });
  bulletList(s, ["모바일 중심 구매로 문의와 주문 대응 속도 기대가 올라갑니다.", "배송 추적과 반품 경험이 구매 결정에 직접 영향을 줍니다."], 1.14, 4.72, 4.8, { size: 9.2, gap: 0.38 });
  card(s, 6.85, 4.0, 5.65, 1.55, { fill: C.cream });
  s.addText("자동화 기회", { x: 7.13, y: 4.28, w: 1.7, h: 0.22, fontSize: 12, bold: true, color: C.green, fontFace: "Malgun Gothic", margin: 0 });
  bulletList(s, ["CS 답변 초안과 배송/반품 안내를 표준화합니다.", "상품 설명과 리뷰 요약을 빠르게 만들고 품질을 일정하게 유지합니다."], 7.17, 4.72, 4.8, { size: 9.2, gap: 0.38 });
  addSourceTag(s, "출처: 통계청 온라인쇼핑동향(2024.12), DHL Delivery & Returns Report 2024", 0.75, 6.28, 6.7);
  addPageNo(s, 3);
}

// 4. Pain points
{
  const s = pptx.addSlide();
  addBg(s, C.cream);
  title(s, "여성용 가방 쇼핑몰의 페인포인트", "문제는 도구 부족보다 반복 업무가 사람에게 몰리는 구조입니다.");
  addImageCover(s, img("problem-workload.png"), 6.8, 1.25, 5.98, 3.36);
  s.addShape(pptx.ShapeType.rect, { x: 6.8, y: 1.25, w: 5.98, h: 3.36, fill: { color: C.green, transparency: 84 }, line: { transparency: 100 } });
  const pains = [
    ["상품 상세", "소재, 수납, 착용 장면 설명을 매번 새로 작성"],
    ["문의 응대", "배송, 교환, 사이즈·수납 문의가 반복"],
    ["반품 관리", "사진과 실제 차이, 변심, 품질 이슈를 분류하기 어려움"],
    ["콘텐츠", "신상품마다 상세, SNS, 메시지 문구가 필요"],
    ["재고 신호", "리뷰·반품·문의가 재고 판단으로 연결되지 않음"],
  ];
  pains.forEach((p, i) => {
    const y = 1.45 + i * 0.83;
    card(s, 0.75, y, 5.55, 0.58, { fill: C.white });
    s.addText(String(i + 1).padStart(2, "0"), { x: 1.02, y: y + 0.17, w: 0.33, h: 0.14, fontSize: 7, bold: true, color: C.gold, fontFace: "Arial", margin: 0 });
    s.addText(p[0], { x: 1.53, y: y + 0.13, w: 1.25, h: 0.2, fontSize: 9.5, bold: true, color: C.green, fontFace: "Malgun Gothic", margin: 0 });
    s.addText(p[1], { x: 2.72, y: y + 0.13, w: 3.1, h: 0.2, fontSize: 8.2, color: C.text, fontFace: "Malgun Gothic", margin: 0, fit: "shrink" });
  });
  card(s, 6.8, 4.95, 5.98, 0.85, { fill: "FAF6EE" });
  s.addText("반품은 비용 문제이기도 합니다", { x: 7.12, y: 5.17, w: 2.6, h: 0.2, fontSize: 10.5, bold: true, color: C.green, fontFace: "Malgun Gothic", margin: 0 });
  s.addText("온라인 의류 반품 요인은 사진과 실제 차이, 변심, 배송·품질·서비스 문제로 구분됩니다.", { x: 9.45, y: 5.16, w: 2.85, h: 0.22, fontSize: 7.4, color: C.text, fontFace: "Malgun Gothic", margin: 0, fit: "shrink" });
  addSourceTag(s, "출처: KCI, 온라인 의류 쇼핑몰 반품 요인 연구(2021)", 0.75, 6.28, 4.45);
  addPageNo(s, 4);
}

// 5. Bottleneck map
{
  const s = pptx.addSlide();
  addBg(s, C.white);
  title(s, "현재 업무 병목 지도", "병목을 한눈에 보면 자동화 우선순위가 보입니다.");
  const steps = [
    ["상품 등록", "사진 선별\n상세 설명"],
    ["문의 응대", "배송·교환\n착용감 질문"],
    ["주문/배송", "송장 확인\n상태 안내"],
    ["반품/교환", "사유 분류\n비용 안내"],
    ["마케팅", "리뷰 요약\n캠페인 문구"],
  ];
  steps.forEach((st, i) => {
    const x = 0.7 + i * 2.52;
    card(s, x, 2.1, 1.9, 1.25, { fill: i % 2 === 0 ? C.cream : "F7F5F1" });
    s.addText(st[0], { x: x + 0.18, y: 2.37, w: 1.55, h: 0.22, fontSize: 10.2, bold: true, color: C.green, fontFace: "Malgun Gothic", align: "center", margin: 0, fit: "shrink" });
    s.addText(st[1], { x: x + 0.22, y: 2.78, w: 1.46, h: 0.38, fontSize: 8.2, color: C.muted, fontFace: "Malgun Gothic", align: "center", margin: 0, fit: "shrink" });
    if (i < steps.length - 1) s.addText("→", { x: x + 2.06, y: 2.55, w: 0.3, h: 0.2, fontSize: 18, color: C.gold, fontFace: "Arial", margin: 0 });
  });
  const cols = [1.3, 3.25, 3.25, 3.4];
  const rowY = [4.35, 4.9];
  const data = [
    ["병목", "대표가 직접 판단", "반복 문구 재작성", "데이터가 다음 행동으로 안 이어짐"],
    ["자동화", "분류 기준 만들기", "초안 생성", "주간 개선 리포트"],
  ];
  let xx = 1.05;
  data.forEach((row, r) => {
    xx = 1.05;
    row.forEach((cell, c) => {
      const fill = r === 0 ? "F7F5F1" : C.white;
      s.addShape(pptx.ShapeType.rect, {
        x: xx,
        y: rowY[r],
        w: cols[c],
        h: 0.55,
        fill: { color: fill },
        line: { color: C.softLine, width: 0.7 },
      });
      s.addText(cell, {
        x: xx + 0.08,
        y: rowY[r] + 0.18,
        w: cols[c] - 0.16,
        h: 0.14,
        fontFace: "Malgun Gothic",
        fontSize: 8.1,
        bold: c === 0,
        color: c === 0 ? C.green : C.text,
        margin: 0,
        align: c === 0 ? "center" : "left",
        fit: "shrink",
      });
      xx += cols[c];
    });
  });
  s.addShape(pptx.ShapeType.roundRect, { x: 1.65, y: 6.0, w: 10.0, h: 0.45, rectRadius: 0.09, fill: { color: C.green }, line: { color: C.green } });
  s.addText("우선순위: 문의 응대 초안 → 상품 상세 초안 → 반품 사유 리포트", { x: 2.0, y: 6.14, w: 9.3, h: 0.14, fontSize: 9, bold: true, color: C.white, fontFace: "Malgun Gothic", align: "center", margin: 0, fit: "shrink" });
  addPageNo(s, 5);
}

// 6. Codex solution
{
  const s = pptx.addSlide();
  addBg(s, C.green);
  title(s, "Codex 기반 자동화 솔루션", "Codex는 대표와 직원이 쓰는 업무 초안 생성기로 배치합니다.", { dark: true, w: 7.2 });
  addImageCover(s, img("automation-workflow.png"), 7.4, 1.18, 5.5, 3.1);
  s.addShape(pptx.ShapeType.rect, { x: 7.4, y: 1.18, w: 5.5, h: 3.1, fill: { color: C.green, transparency: 82 }, line: { transparency: 100 } });
  const items = [
    ["상품 상세 초안", "소재·수납·착용 상황 설명"],
    ["CS 답변 초안", "배송·교환·반품 문의별 응대"],
    ["리뷰 요약", "칭찬·불만·개선 포인트 추출"],
    ["주간 리포트", "문의·반품·콘텐츠 작업 묶음"],
    ["캠페인 문구", "신상품·재입고·리뷰 기반 메시지"],
  ];
  items.forEach((it, i) => {
    const x = 0.75 + (i % 2) * 3.15;
    const y = 1.72 + Math.floor(i / 2) * 1.15;
    card(s, x, y, 2.75, 0.78, { fill: "2B5148", line: "4E6A61", shadow: false });
    s.addText(it[0], { x: x + 0.2, y: y + 0.14, w: 2.35, h: 0.18, fontSize: 9.5, bold: true, color: C.white, fontFace: "Malgun Gothic", margin: 0, fit: "shrink" });
    s.addText(it[1], { x: x + 0.2, y: y + 0.43, w: 2.35, h: 0.14, fontSize: 6.8, color: "DDE8E3", fontFace: "Malgun Gothic", margin: 0, fit: "shrink" });
  });
  s.addShape(pptx.ShapeType.roundRect, { x: 0.82, y: 5.55, w: 11.75, h: 0.55, rectRadius: 0.1, fill: { color: C.white }, line: { color: C.white } });
  s.addText("운영 원칙: AI가 초안을 만들고, 사람은 검토·승인·브랜드 톤 조정에 집중합니다.", { x: 1.15, y: 5.72, w: 11.05, h: 0.16, fontSize: 9.2, bold: true, color: C.green, fontFace: "Malgun Gothic", align: "center", margin: 0, fit: "shrink" });
  addSourceTag(s, "근거: McKinsey, 리테일 생성형 AI는 마케팅·상업화·물류·백오피스 효율화에 적용 가능", 0.75, 6.45, 6.65, true);
  addPageNo(s, 6, true);
}

// 7. 4-week plan
{
  const s = pptx.addSlide();
  addBg(s, C.cream);
  title(s, "4주 컨설팅 실행안", "큰 시스템보다 바로 쓰는 업무 흐름 1~2개부터 만듭니다.");
  const weeks = [
    ["1주차", "업무 진단", "상품·CS·반품 업무 흐름과 반복 문구를 수집"],
    ["2주차", "자동화 설계", "우선 업무 1~2개와 검토 기준을 확정"],
    ["3주차", "시스템 구축", "Codex 프롬프트, 템플릿, 파일 구조 제작"],
    ["4주차", "운영 정착", "사용 가이드, 검수표, 다음 확장 과제 정리"],
  ];
  weeks.forEach((wk, i) => {
    const x = 0.78 + i * 3.05;
    card(s, x, 2.0, 2.55, 2.6, { fill: i === 1 || i === 2 ? C.white : "F7F5F1" });
    s.addText(wk[0], { x: x + 0.22, y: 2.28, w: 0.8, h: 0.16, fontSize: 7.2, bold: true, color: C.gold, fontFace: "Malgun Gothic", margin: 0 });
    s.addText(wk[1], { x: x + 0.22, y: 2.58, w: 2.05, h: 0.25, fontSize: 13, bold: true, color: C.green, fontFace: "Malgun Gothic", margin: 0, fit: "shrink" });
    s.addShape(pptx.ShapeType.line, { x: x + 0.22, y: 3.03, w: 0.62, h: 0, line: { color: C.gold, width: 1.5 } });
    s.addText(wk[2], { x: x + 0.22, y: 3.32, w: 2.08, h: 0.55, fontSize: 8.2, color: C.text, fontFace: "Malgun Gothic", margin: 0, fit: "shrink", breakLine: false });
    if (i < weeks.length - 1) s.addText("→", { x: x + 2.72, y: 3.05, w: 0.3, h: 0.2, fontSize: 16, color: C.gold, fontFace: "Arial", margin: 0 });
  });
  s.addShape(pptx.ShapeType.roundRect, { x: 1.15, y: 5.35, w: 11.0, h: 0.58, rectRadius: 0.1, fill: { color: C.green }, line: { color: C.green } });
  s.addText("파일럿 후보: CS 답변 초안 + 상품 상세페이지 초안 + 반품 사유 주간 리포트", { x: 1.55, y: 5.53, w: 10.2, h: 0.16, fontSize: 9.5, bold: true, color: C.white, fontFace: "Malgun Gothic", align: "center", margin: 0, fit: "shrink" });
  addPageNo(s, 7);
}

// 8. KPIs
{
  const s = pptx.addSlide();
  addBg(s, C.white);
  title(s, "기대 효과와 측정 지표", "자동화 효과는 시간, 품질, 속도 지표로 검수합니다.");
  const metrics = [
    ["응답시간", "첫 답변까지 걸린 시간", "CS 문의 대응"],
    ["콘텐츠 제작시간", "상품 1개 등록 준비 시간", "상세·SNS 문구"],
    ["반품 사유 분석", "주간 주요 사유와 개선 과제", "상품 설명 보완"],
    ["재구매 캠페인", "리뷰·구매 이력 기반 메시지 실행률", "마케팅 운영"],
  ];
  metrics.forEach((m, i) => {
    const x = 0.8 + (i % 2) * 6.05;
    const y = 1.8 + Math.floor(i / 2) * 1.55;
    card(s, x, y, 5.45, 1.15, { fill: i === 0 ? "FAF6EE" : C.cream });
    s.addText(m[0], { x: x + 0.26, y: y + 0.22, w: 1.7, h: 0.24, fontSize: 12, bold: true, color: C.green, fontFace: "Malgun Gothic", margin: 0 });
    s.addText(m[1], { x: x + 2.05, y: y + 0.24, w: 2.8, h: 0.2, fontSize: 8.4, color: C.text, fontFace: "Malgun Gothic", margin: 0, fit: "shrink" });
    pill(s, m[2], x + 0.28, y + 0.7, 1.8, i === 0 ? C.gold : C.accent);
  });
  s.addShape(pptx.ShapeType.roundRect, { x: 0.95, y: 5.45, w: 11.35, h: 0.65, rectRadius: 0.1, fill: { color: C.green }, line: { color: C.green } });
  s.addText("수치는 고객사 실제 운영 데이터로 기준선을 잡고, 파일럿 전후 변화를 비교합니다.", {
    x: 1.35, y: 5.65, w: 10.55, h: 0.18, fontSize: 9.4, bold: true, color: C.white, fontFace: "Malgun Gothic", align: "center", margin: 0, fit: "shrink",
  });
  addSourceTag(s, "근거: Zendesk 2025 CX Trends, AI copilot·개인화·자동 응대 기대 상승", 0.75, 6.55, 5.4);
  addPageNo(s, 8);
}

// 9. Risk
{
  const s = pptx.addSlide();
  addBg(s, C.cream);
  title(s, "리스크와 관리 방안", "사람이 검토하는 지점을 남겨 안전하게 운영합니다.");
  const rows = [
    ["리스크", "현장에 생길 수 있는 문제", "관리 방안"],
    ["AI 오류", "상품 소재, 배송 조건, 재고 상태를 잘못 쓸 수 있음", "최종 발행 전 사람 검토 체크리스트 운영"],
    ["보안", "고객정보와 주문정보가 외부 도구에 섞일 수 있음", "민감정보 제외 기준과 사용 가능 데이터 범위 설정"],
    ["브랜드 톤", "답변이 쇼핑몰 말투와 다르게 나갈 수 있음", "브랜드 말투 예시와 금지 표현을 프롬프트에 반영"],
    ["직원 사용성", "도구가 복잡하면 다시 대표에게 일이 몰림", "버튼처럼 따라 쓰는 템플릿과 1페이지 사용 가이드 제공"],
  ];
  const colW = [1.35, 4.55, 5.95];
  const rowH = [0.5, 0.78, 0.78, 0.78, 0.78];
  let yy = 1.7;
  rows.forEach((row, r) => {
    let xx = 0.75;
    row.forEach((cell, c) => {
      s.addShape(pptx.ShapeType.rect, {
        x: xx,
        y: yy,
        w: colW[c],
        h: rowH[r],
        fill: { color: r === 0 ? C.green : C.white },
        line: { color: r === 0 ? C.green : C.softLine, width: 0.7 },
      });
      s.addText(cell, {
        x: xx + 0.08,
        y: yy + (r === 0 ? 0.17 : 0.24),
        w: colW[c] - 0.16,
        h: r === 0 ? 0.14 : 0.2,
        fontFace: "Malgun Gothic",
        fontSize: r === 0 ? 7.8 : 7.4,
        bold: r === 0 || c === 0,
        color: r === 0 ? C.white : c === 0 ? C.green : C.text,
        margin: 0,
        align: c === 0 ? "center" : "left",
        fit: "shrink",
      });
      xx += colW[c];
    });
    yy += rowH[r];
  });
  s.addShape(pptx.ShapeType.roundRect, { x: 1.2, y: 6.0, w: 10.85, h: 0.5, rectRadius: 0.1, fill: { color: "FAF6EE" }, line: { color: C.gold, width: 0.8 } });
  s.addText("원칙: AI는 자동 발행자가 아니라, 사람이 검토할 초안을 빠르게 만드는 보조자입니다.", { x: 1.58, y: 6.15, w: 10.05, h: 0.16, fontSize: 9.1, bold: true, color: C.green, fontFace: "Malgun Gothic", align: "center", margin: 0, fit: "shrink" });
  addPageNo(s, 9);
}

// 10. Next steps
{
  const s = pptx.addSlide();
  addBg(s, C.green);
  title(s, "다음 단계", "첫 단계는 “자동화할 업무 1개”를 고르는 것입니다.", { dark: true });
  const steps = [
    ["01", "반복 업무 목록 확인", "상품 등록, CS, 반품, 콘텐츠 업무를 나눠 봅니다."],
    ["02", "파일럿 업무 선정", "효과가 잘 보이고 자료 준비가 쉬운 업무 1개를 고릅니다."],
    ["03", "자료 준비", "상품 정보, FAQ, 반품 사유, 기존 문구를 모읍니다."],
    ["04", "4주 일정 확정", "담당자, 검토 방식, 산출물을 확정합니다."],
  ];
  steps.forEach((st, i) => {
    const y = 1.68 + i * 1.03;
    card(s, 1.05, y, 11.2, 0.72, { fill: "2B5148", line: "4E6A61", shadow: false });
    s.addText(st[0], { x: 1.38, y: y + 0.2, w: 0.42, h: 0.16, fontSize: 8, bold: true, color: C.gold, fontFace: "Arial", margin: 0 });
    s.addText(st[1], { x: 2.05, y: y + 0.18, w: 2.2, h: 0.2, fontSize: 10.3, bold: true, color: C.white, fontFace: "Malgun Gothic", margin: 0 });
    s.addText(st[2], { x: 4.48, y: y + 0.19, w: 6.8, h: 0.18, fontSize: 8.4, color: "DDE8E3", fontFace: "Malgun Gothic", margin: 0, fit: "shrink" });
  });
  s.addShape(pptx.ShapeType.roundRect, { x: 2.2, y: 6.35, w: 8.9, h: 0.5, rectRadius: 0.1, fill: { color: C.white }, line: { color: C.white } });
  s.addText("권장 파일럿: CS 답변 초안 자동화부터 시작", { x: 2.55, y: 6.51, w: 8.2, h: 0.14, fontSize: 9.2, bold: true, color: C.green, fontFace: "Malgun Gothic", align: "center", margin: 0, fit: "shrink" });
  addPageNo(s, 10, true);
}

const outFile = path.join(OUT, "ai-automation-consulting-womens-bag-shop.pptx");

(async () => {
  await pptx.writeFile({ fileName: outFile });
  console.log(outFile);
})().catch((err) => {
  console.error(err);
  process.exit(1);
});
