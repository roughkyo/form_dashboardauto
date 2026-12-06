"""설문 엑셀 템플릿 생성 + 로컬 인터랙티브 프리뷰 HTML 조립 스크립트."""
from pathlib import Path
import json
import re
import shutil
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

ROOT = Path(__file__).resolve().parent.parent
ROSTER_JSON = ROOT / "secondary_data" / "roster_teachers.json"
OUT_XLSX = ROOT / "secondary_data" / "AI_디지털_수업_긍정사례_설문조사.xlsx"
DRIVE_TARGET_DIR = Path(r"G:\.shortcut-targets-by-id\17l6Bjmm7gv9846JIprYj1rnhFNVWWkz2\26.AI디지털관련 설문(3기)")
APPS_SCRIPT_DIR = ROOT / "apps_script"
PREVIEW_HTML = ROOT / "intermediate_results" / "dashboard_preview.html"


def build_survey_workbook() -> Path:
    wb = openpyxl.Workbook()

    # 1. 설문응답 시트 (선생님들이 직접 입력하는 시트)
    ws = wb.active
    ws.title = "설문응답"
    headers = [
        "타임스탬프",
        "학교 및 성명",
        "1️⃣ 자주 사용하는 AI / 디지털 도구 이름",
        "2️⃣ 어떤 상황에서?",
        "3️⃣ 구체적으로 어떻게 활용하였는지 적어주세요",
        "4️⃣ 지금은 잘 활용하고 있나요?",
        "5️⃣ 자료 링크를 올려주실 수 있을까요?",
    ]
    ws.append(headers)

    # 첨부 이미지 1과 동일한 광양고 양석재 선생님 예시 행
    ws.append([
        "2026-12-05 09:00",
        "광양고 양석재",
        "패들렛 & 구글스프레드 시트",
        "수업: 프로젝트 수업에서 학생작품 갤러리 생성",
        "학생들의 수행 과정을 업로드하고, 피드백 할 때 활용함.",
        "항상 사용하고 있음. 유료구독자",
        "https://padlet.com/yangphago/2-k-m6nzqtyc2ggbgerz",
    ])

    header_fill = PatternFill("solid", fgColor="1E1B4B")
    header_font = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
    thin_side = Side(style="thin", color="E2E8F0")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.row_dimensions[1].height = 38
    widths = [18, 20, 28, 34, 48, 26, 38]
    for col_idx, width in enumerate(widths, start=1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = width
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    example_fill = PatternFill("solid", fgColor="F5F3FF")
    body_font = Font(name="맑은 고딕", size=10, color="0F172A")
    for row_idx in range(2, 102):
        ws.row_dimensions[row_idx].height = 28 if row_idx > 2 else 42
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=row_idx, column=col_idx)
            c.font = body_font
            c.alignment = Alignment(vertical="top", wrap_text=True)
            c.border = border
            if row_idx == 2:
                c.fill = example_fill

    ws.freeze_panes = "A2"

    # 2. 연수대상자 시트 (참고용 명단)
    if ROSTER_JSON.exists():
        roster = json.loads(ROSTER_JSON.read_text(encoding="utf-8"))
        ws_r = wb.create_sheet("연수대상자")
        r_headers = ["학교급", "연번", "소속기관", "직위", "성명", "분반", "1,2교시 분반-모둠", "모둠"]
        ws_r.append(r_headers)
        for col_idx in range(1, len(r_headers) + 1):
            c = ws_r.cell(row=1, column=col_idx)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center", vertical="center")
        for item in roster:
            ws_r.append([
                item.get("학교급", ""),
                item.get("연번", ""),
                item.get("소속기관", ""),
                item.get("직위", ""),
                item.get("성명", ""),
                item.get("분반", ""),
                item.get("교시분반모둠", ""),
                item.get("모둠", ""),
            ])
        ws_r.freeze_panes = "A2"

    # 3. 보조 캐시 시트
    ws_c = wb.create_sheet("분석캐시")
    ws_c.append(["rowHash", "keywords", "clusterId", "clusterName", "summary", "tools", "updatedAt"])
    ws_c.sheet_state = "hidden"

    wb.save(OUT_XLSX)
    return OUT_XLSX


def build_local_preview_html() -> Path:
    styles = (APPS_SCRIPT_DIR / "Styles.html").read_text(encoding="utf-8")
    index_html = (APPS_SCRIPT_DIR / "Index.html").read_text(encoding="utf-8")
    scripts = (APPS_SCRIPT_DIR / "Scripts.html").read_text(encoding="utf-8")

    # Apps Script <?!= include('...'); ?> 치환
    html = index_html.replace("<?!= include('Styles'); ?>", styles)
    html = html.replace("<?!= JSON.stringify(typeof modalAdminToken !== 'undefined' ? modalAdminToken : '') ?>", '""')

    demo_bootstrap = r"""
<script>
  // 로컬 QA 및 시연용 실시간 시뮬레이션 엔진 (Apps Script 백엔드 로직 미러링)
  const DEMO_CLUSTERS = [
    { id: 'collaboration', name: '프로젝트·협업 갤러리', shortName: '협업·갤러리', color: '#6366F1', bg: '#EEF2FF', description: '학생 산출물 공유, 모둠 활동, 실시간 보드 협업 중심 활용', keywords: ['패들렛','갤러리','프로젝트','모둠','협업','공유','작품','댓글'] },
    { id: 'feedback', name: '형성평가·실시간 피드백', shortName: '평가·피드백', color: '#10B981', bg: '#ECFDF5', description: '수행 과정 점검, 퀴즈·설문 기반 즉각적 피드백 및 성찰', keywords: ['피드백','평가','형성평가','퀴즈','수행','점검','카훗','퀴지즈','멘티미터'] },
    { id: 'genai', name: '생성형 AI·개별화 학습', shortName: '생성형 AI·맞춤', color: '#8B5CF6', bg: '#F5F3FF', description: 'ChatGPT·Gemini 등을 활용한 질문 생성, 맞춤형 튜터링·글쓰기 지원', keywords: ['chatgpt','gemini','notebooklm','프롬프트','질문','맞춤','에세이','독해'] },
    { id: 'creative', name: '시각·멀티미디어 창작', shortName: '창작·시각화', color: '#F59E0B', bg: '#FFFBEB', description: '포스터, 카드뉴스, 인포그래픽, 영상·웹툰·음악 등 디지털 창작', keywords: ['캔바','미리캔버스','카드뉴스','포스터','suno','주제곡','창작','제작'] },
    { id: 'data', name: '데이터·탐구·시뮬레이션', shortName: '데이터·탐구', color: '#0EA5E9', bg: '#F0F9FF', description: '스프레드시트·코딩·시뮬레이션 도구를 활용한 데이터 수집과 분석', keywords: ['스프레드시트','데이터','그래프','실험','탐구','알지오매스','추세선'] },
    { id: 'workflow', name: '수업 설계·학급경영 자동화', shortName: '설계·자동화', color: '#EC4899', bg: '#FDF2F8', description: '수업 자료 구조화, 루브릭·생활기록부 지원, 학급 운영 효율화', keywords: ['노션','클래스룸','포트폴리오','아카이빙','세특','루브릭'] }
  ];

  const INITIAL_CASES = [
    { rowNumber: 2, timeLabel: '12/05 09:00', respondent: '광양고 양석재', rawTools: '패들렛 & 구글스프레드 시트', tools: ['패들렛', '구글 스프레드시트'], situation: '수업: 프로젝트 수행평가 학생작품 갤러리 생성', details: '학생들의 수행평가 과정을 업로드하고, 피드백 할 때 활용함.', usageStatus: '항상 사용하고 있음. 유료구독자', usageTier: 'high', resourceLink: 'https://padlet.com/yangphago/2-k-m6nzqtyc2ggbgerz', hasLink: true, keywords: ['패들렛', '구글 스프레드시트', '수행평가', '프로젝트', '갤러리', '피드백'], clusterId: 'collaboration', clusterName: '프로젝트·협업 갤러리', summary: '패들렛 & 구글스프레드 시트 활용 · 프로젝트 수행평가 학생작품 갤러리 및 피드백' },
    { rowNumber: 3, timeLabel: '12/05 09:12', respondent: '순천매산고 김지훈', rawTools: 'ChatGPT & 구글 설문/폼', tools: ['ChatGPT', '구글 설문/폼'], situation: '수업: 비문학 독해 수행평가 질문 생성 및 자기평가 루브릭', details: '학생들이 지문을 읽고 AI에게 핵심 질문을 던지며 오개념을 스스로 점검하고 구글 폼으로 성찰 일지를 제출함.', usageStatus: '매주 2~3회 꾸준히 활용 중', usageTier: 'high', resourceLink: '', hasLink: false, keywords: ['ChatGPT', '구글 설문/폼', '수행평가', '독해', '질문생성', '자기평가'], clusterId: 'genai', clusterName: '생성형 AI·개별화 학습', summary: 'ChatGPT & 구글 폼 활용 · 비문학 독해 수행평가 질문 생성 및 자기평가 성찰' },
    { rowNumber: 4, timeLabel: '12/05 09:18', respondent: '여수고 박서연', rawTools: '캔바 & 패들렛', tools: ['캔바', '패들렛'], situation: '수업: 사회 탐구 카드뉴스 제작 및 동료 평가 전시회', details: '모둠별로 지역 사회 문제 해결 카드뉴스를 캔바로 제작해 패들렛에 올리고 서로 좋아요와 피드백 댓글을 남김.', usageStatus: '항상 사용하고 있음. 교사 인증 무료계정 활용', usageTier: 'high', resourceLink: 'https://www.canva.com', hasLink: true, keywords: ['캔바', '패들렛', '카드뉴스', '모둠활동', '동료평가', '전시회'], clusterId: 'creative', clusterName: '시각·멀티미디어 창작', summary: '캔바 & 패들렛 활용 · 사회 탐구 카드뉴스 제작 및 동료 평가 전시' },
    { rowNumber: 5, timeLabel: '12/05 09:24', respondent: '나주고 최순화', rawTools: '구글 스프레드시트 & 알지오매스', tools: ['구글 스프레드시트', '알지오매스'], situation: '수업: 과학·수학 실험 데이터 실시간 공동 수집 및 그래프 해석', details: '모둠별 실험 측정값을 하나의 구글 스프레드시트에 동시에 입력하고, 자동 생성된 추세선과 그래프를 비교 토론함.', usageStatus: '항상 사용하고 있음', usageTier: 'high', resourceLink: '', hasLink: false, keywords: ['구글 스프레드시트', '알지오매스', '실험데이터', '공동수집', '그래프', '추세선'], clusterId: 'data', clusterName: '데이터·탐구·시뮬레이션', summary: '구글 스프레드시트 & 알지오매스 · 실험 데이터 실시간 공동 수집 및 그래프 해석' },
    { rowNumber: 6, timeLabel: '12/05 09:31', respondent: '목포홍일고 이도현', rawTools: '카훗 & 퀴지즈', tools: ['카훗', '퀴지즈'], situation: '수업: 단원 마무리 형성평가 및 오개념 즉시 교정', details: '수업 마지막 10분간 퀴지즈 실시간 게임으로 핵심 개념 성취도를 확인하고 오답률이 높은 문항을 바로 재설명함.', usageStatus: '매 단원마다 활용 중', usageTier: 'high', resourceLink: '', hasLink: false, keywords: ['카훗', '퀴지즈', '형성평가', '오개념', '실시간퀴즈', '피드백'], clusterId: 'feedback', clusterName: '형성평가·실시간 피드백', summary: '카훗 & 퀴지즈 활용 · 단원 마무리 형성평가 및 오개념 즉시 교정' },
    { rowNumber: 7, timeLabel: '12/05 09:37', respondent: '광양백운고 정은주', rawTools: 'Gemini & NotebookLM', tools: ['Gemini', 'NotebookLM'], situation: '수업: 영어 에세이 초안 피드백 및 어휘 수준별 학습지 제작', details: '학생 수준별 읽기 자료를 Gemini로 재구성하고, 에세이 작성 후 문법·논리 구조 피드백 프롬프트를 제공해 자기주도 퇴고를 유도함.', usageStatus: '유료구독 중이며 매일 활용함', usageTier: 'high', resourceLink: '', hasLink: false, keywords: ['Gemini', 'NotebookLM', '에세이', '수준별학습', '피드백', '퇴고'], clusterId: 'genai', clusterName: '생성형 AI·개별화 학습', summary: 'Gemini & NotebookLM 활용 · 영어 에세이 피드백 및 수준별 학습지 제작' },
    { rowNumber: 8, timeLabel: '12/05 09:42', respondent: '강진고 선인영', rawTools: '패들렛 & 멘티미터', tools: ['패들렛', '멘티미터'], situation: '수업: 과학 탐구 가설 설정 워드클라우드 브레인스토밍', details: '수업 도입 단계에서 멘티미터로 학생들의 사전 개념 키워드를 실시간 시각화한 뒤 패들렛에 가설을 공유함.', usageStatus: '자주 활용하고 있음', usageTier: 'high', resourceLink: '', hasLink: false, keywords: ['패들렛', '멘티미터', '가설설정', '브레인스토밍', '시각화', '공유'], clusterId: 'collaboration', clusterName: '프로젝트·협업 갤러리', summary: '패들렛 & 멘티미터 활용 · 과학 탐구 가설 설정 브레인스토밍' },
    { rowNumber: 9, timeLabel: '12/05 09:48', respondent: '해남고 오민석', rawTools: '노션 & 구글 클래스룸', tools: ['노션', '구글 클래스룸'], situation: '수업: 한 학기 프로젝트 포트폴리오 아카이빙 및 세특 기초자료 관리', details: '학생별 수행 과정을 노션 템플릿에 누적 기록하게 하고 교사가 주간 코멘트를 달아 과정중심평가 근거로 활용함.', usageStatus: '항상 사용하고 있음', usageTier: 'high', resourceLink: '', hasLink: false, keywords: ['노션', '구글 클래스룸', '포트폴리오', '아카이빙', '과정중심평가', '세특'], clusterId: 'workflow', clusterName: '수업 설계·학급경영 자동화', summary: '노션 & 클래스룸 활용 · 프로젝트 포트폴리오 아카이빙 및 과정중심평가' },
    { rowNumber: 10, timeLabel: '12/05 09:55', respondent: '영암고 한수진', rawTools: '미리캔버스 & Suno', tools: ['미리캔버스', 'Suno/음악AI'], situation: '수업: 역사 인물 스토리텔링 포스터 및 주제곡 제작 프로젝트', details: '역사 인물의 핵심 업적을 조사해 미리캔버스 포스터를 만들고, Suno로 인물 테마곡을 제작해 발표회를 진행함.', usageStatus: '종종 프로젝트 수업에서 활용 중', usageTier: 'medium', resourceLink: '', hasLink: false, keywords: ['미리캔버스', 'Suno/음악AI', '스토리텔링', '포스터', '주제곡', '발표회'], clusterId: 'creative', clusterName: '시각·멀티미디어 창작', summary: '미리캔버스 & Suno 활용 · 역사 인물 포스터 및 테마곡 제작 발표' }
  ];

  function buildDemoPayload(cases) {
    const total = cases.length;
    const schools = new Set(cases.map(c => c.respondent.split(' ')[0]));
    const toolMap = {};
    const kwMap = {};
    const clMap = {};
    DEMO_CLUSTERS.forEach(c => clMap[c.id] = 0);
    let highCnt = 0, linkCnt = 0;

    const kwCasesMap = {};
    cases.forEach(c => {
      if (c.usageTier === 'high') highCnt++;
      if (c.hasLink) linkCnt++;
      clMap[c.clusterId] = (clMap[c.clusterId] || 0) + 1;
      c.tools.forEach(t => toolMap[t] = (toolMap[t] || 0) + 1);
      c.keywords.forEach(k => {
        kwMap[k] = (kwMap[k] || 0) + 1;
        if (!kwCasesMap[k]) kwCasesMap[k] = [];
        kwCasesMap[k].push(c);
      });
    });

    const topTools = Object.entries(toolMap).sort((a,b) => b[1]-a[1]).map(([name, count]) => ({ name, count, share: Math.round(count/total*100) }));
    const wordCloud = Object.entries(kwMap).sort((a,b) => b[1]-a[1]).map(([word, count]) => ({ word, count }));
    const mainstream = new Set(wordCloud.slice(0, 5).map(w => w.word));
    const edgeCaseKeywords = Object.entries(kwCasesMap)
      .filter(([w, list]) => !mainstream.has(w) && list.length === 1)
      .map(([w, list]) => {
        const s = list[0];
        return {
          word: w,
          count: list.length,
          rarityPct: Math.max(1, Math.round(list.length / total * 100)),
          sampleRespondent: s.respondent,
          sampleTools: s.rawTools,
          sampleCluster: s.clusterName,
          sampleSummary: s.summary,
          sampleLink: s.resourceLink
        };
      })
      .slice(0, 12);
    const clusterStats = DEMO_CLUSTERS.map(c => {
      const members = cases.filter(x => x.clusterId === c.id);
      const localKw = {};
      members.forEach(m => m.keywords.forEach(k => localKw[k] = (localKw[k] || 0) + 1));
      return {
        ...c,
        count: clMap[c.id],
        share: total ? Math.round(clMap[c.id] / total * 100) : 0,
        topKeywords: Object.entries(localKw).sort((a,b)=>b[1]-a[1]).slice(0,4).map(x=>x[0])
      };
    }).sort((a,b) => b.count - a.count);

    const highRate = total ? Math.round(highCnt / total * 100) : 0;
    const linkRate = total ? Math.round(linkCnt / total * 100) : 0;

    return {
      spreadsheetTitle: 'AI·디지털 수업 긍정적 사례 설문조사',
      spreadsheetUrl: 'https://drive.google.com/drive/folders/17l6Bjmm7gv9846JIprYj1rnhFNVWWkz2',
      liveVersion: String(total),
      geminiEnabled: false,
      updatedAt: '2026-12-05 09:55:00 (프리뷰)',
      clustersMeta: DEMO_CLUSTERS,
      cases: cases.slice().reverse(),
      stats: {
        totalResponses: total,
        uniqueSchools: schools.size,
        uniqueTools: topTools.length,
        highUsageCount: highCnt,
        highUsageRate: highRate,
        linkCount: linkCnt,
        linkShareRate: linkRate,
        topTools: topTools.slice(0, 10),
        wordCloud: wordCloud,
        edgeCaseKeywords: edgeCaseKeywords,
        clusterStats: clusterStats,
        timeline: cases.map((c, idx) => ({ label: c.timeLabel.slice(6), count: 1, cumulative: idx + 1 })),
        executiveSummary: {
          headline: `현재 ${schools.size}개 학교에서 총 ${total}건의 수업 사례가 공유되었으며, '${clusterStats[0].name}'(${clusterStats[0].share}%) 중심의 활용이 가장 두드러집니다.`,
          bullets: [
            `가장 활발히 활용되는 도구는 ${topTools[0]?.name} · ${topTools[1]?.name}이며, 전체 사례의 ${highRate}%가 현재도 꾸준히 지속 활용 중입니다.`,
            `핵심 반복 키워드는 [${wordCloud.slice(0,5).map(w=>w.word).join(', ')}] 순으로 나타나며, 학생 참여·피드백·산출물 공유에 집중되어 있습니다.`,
            `실제 수업 자료 링크가 함께 공유된 사례는 ${linkRate}%로, 현장 교사 간 즉시 수업 벤치마킹이 가능합니다.`
          ],
          highlights: cases.slice(0, 3).map(c => ({
            respondent: c.respondent,
            tools: c.tools.join(', '),
            clusterName: c.clusterName,
            summary: c.summary,
            resourceLink: c.resourceLink
          }))
        }
      }
    };
  }

  window.__LOCAL_CASES__ = [...INITIAL_CASES];
  window.__LOCAL_DEMO_DATA__ = buildDemoPayload(window.__LOCAL_CASES__);
  window.__LOCAL_DEMO_SUBMIT__ = function(payload) {
    const combined = (payload.tools + ' ' + payload.situation + ' ' + payload.details).toLowerCase();
    let best = DEMO_CLUSTERS[0];
    let bestScore = -1;
    DEMO_CLUSTERS.forEach(c => {
      let sc = 0;
      c.keywords.forEach(k => { if (combined.includes(k)) sc++; });
      if (sc > bestScore) { bestScore = sc; best = c; }
    });
    const kws = payload.tools.split(/[&,]/).map(s => s.trim()).filter(Boolean);
    kws.push(...payload.situation.replace(/^수업:\s*/,'').split(/\s+/).filter(w => w.length >= 2).slice(0, 3));
    const newCase = {
      rowNumber: window.__LOCAL_CASES__.length + 2,
      timeLabel: '방금 전',
      respondent: payload.respondent,
      rawTools: payload.tools,
      tools: payload.tools.split(/[&,]/).map(s => s.trim()).filter(Boolean),
      situation: payload.situation,
      details: payload.details,
      usageStatus: payload.status,
      usageTier: /항상|매일|꾸준|자주/.test(payload.status) ? 'high' : 'medium',
      resourceLink: payload.link,
      hasLink: /^https?:\/\//i.test(payload.link || ''),
      keywords: Array.from(new Set(kws)).slice(0, 6),
      clusterId: best.id,
      clusterName: best.name,
      summary: `${payload.tools} 활용 · ${payload.situation || payload.details}`.slice(0, 68)
    };
    window.__LOCAL_CASES__.push(newCase);
    window.__LOCAL_DEMO_DATA__ = buildDemoPayload(window.__LOCAL_CASES__);
    appData = window.__LOCAL_DEMO_DATA__;
    renderAll();
    showToast('✅ [프리뷰] 새 사례가 등록되어 대시보드와 워드클라우드가 즉시 갱신되었습니다!');
  };
</script>
"""
    html = html.replace("<?!= include('Scripts'); ?>", demo_bootstrap + "\n" + scripts)
    PREVIEW_HTML.write_text(html, encoding="utf-8")
    return PREVIEW_HTML


def copy_to_google_drive(xlsx_path: Path) -> None:
    if not DRIVE_TARGET_DIR.exists():
        print(f"[WARN] Drive target dir not found: {DRIVE_TARGET_DIR}")
        return

    dest_as_dir = DRIVE_TARGET_DIR / "AppsScript_대시보드_소스코드"
    dest_as_dir.mkdir(parents=True, exist_ok=True)
    for f in APPS_SCRIPT_DIR.iterdir():
        if f.is_file():
            shutil.copy2(f, dest_as_dir / f.name)
    print(f"[OK] Copied Apps Script files to: {dest_as_dir}")


if __name__ == "__main__":
    xlsx = build_survey_workbook()
    preview = build_local_preview_html()
    copy_to_google_drive(xlsx)
    print(f"Built Excel: {xlsx}")
    print(f"Built Preview: {preview}")
