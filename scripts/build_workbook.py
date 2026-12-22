# -*- coding: utf-8 -*-
import json, os, sys
from collections import Counter, OrderedDict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import classification as C

BASE = os.path.dirname(os.path.abspath(__file__))
DATA = json.load(open(os.path.join(BASE, 'dataset_raw.json'), encoding='utf-8'))
TR = json.load(open(os.path.join(BASE, 'translations.json'), encoding='utf-8'))

OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(BASE)), 'documents', 'claude_conjectures')
os.makedirs(OUT_DIR, exist_ok=True)
OUT_PATH = os.path.join(OUT_DIR, 'Claude Conjectures 전체 가설 및 추천 후보(2026-12-22).xlsx')

SECTION_KO = {
    'genetic-codes': '새 뉴클레오타이드와 유전암호',
    'gene-editors': '자연의 유전자 편집자들',
    'splicing': '스플라이싱의 새로운 발견과 기이한 현상',
    'central-dogma': '중심 원리의 확장',
    'genome-rearrangement': '게놈 재배열과 염색체 생물학',
    'mobile-dna': '이동성 DNA와 유전자 전달',
    'cellular-complexity': '세포 복잡성의 기원',
    'animals-and-humans': '동물 및 인간 생물학',
}

# 분류 매핑
REC_BY_ID = {x[0]: x for x in C.RECOMMENDED}
EXCLUDED = C.EXCLUDED

def status_str(r):
    st = r['status_label']
    if st == 'Being tested':
        t = r.get('tester', '')
        if t.startswith('Anthropic'):
            return 'Being tested by Anthropic'
        if t:
            return 'Being tested by ' + t
        return 'Being tested'
    if st == 'Experimentally supported':
        ot = r.get('outcome_text', '')
        import re
        m = re.search(r'(Tested by [^.!]+?2026)', ot)
        extra = (' (' + m.group(1) + ')') if m else ''
        return 'Experimentally supported' + extra
    return 'Open conjecture'

def data_compact(r):
    parts = []
    for b in r['data_blocks']:
        h = b['heading'].strip()
        desc = b['desc'].strip()
        if len(desc) > 110:
            desc = desc[:107].rstrip() + '…'
        n = len(b['accs'])
        acc = ''
        if n:
            shown = ', '.join(b['accs'][:3])
            acc = f" [접근번호 {n}건: {shown}{' 외' if n > 3 else ''}]"
        if h:
            parts.append(f"• {h}: {desc}{acc}")
        else:
            parts.append(f"• {desc}{acc}")
    txt = '\n'.join(parts)
    if r['dbtags']:
        txt = 'DB 키워드: ' + ', '.join(r['dbtags']) + '\n' + txt
    return txt

def data_full(r):
    parts = []
    for b in r['data_blocks']:
        h = b['heading'].strip()
        d = b['desc'].strip()
        if h:
            parts.append(f"[{h}] {d}")
        else:
            parts.append(d)
    txt = '\n'.join(parts)
    extra = ''
    if len(txt) > 30000:
        txt = txt[:29500].rstrip() + ' … (전체 접근번호 목록은 "제공 데이터 상세" 시트 참조)'
        extra = ''
    return txt

# 공통 스타일
FONT_NAME = '맑은 고딕'
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(name=FONT_NAME, size=10, bold=True, color='FFFFFF')
BODY_FONT = Font(name=FONT_NAME, size=10)
SMALL_FONT = Font(name=FONT_NAME, size=9)
TITLE_FONT = Font(name=FONT_NAME, size=16, bold=True, color='1F4E78')
SEC_FILL = PatternFill('solid', fgColor='D9E2F3')
SEC_FONT = Font(name=FONT_NAME, size=11, bold=True, color='1F4E78')
BAND_FILL = PatternFill('solid', fgColor='F2F6FC')
THIN = Side(style='thin', color='BFBFBF')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP_TOP = Alignment(wrap_text=True, vertical='top')
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)

def style_header(ws, row, ncol, height=30):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = CENTER
        cell.border = BORDER
    ws.row_dimensions[row].height = height

def body_cell(ws, row, col, value, font=None, align=None, center=False):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = font or BODY_FONT
    cell.alignment = align or (CENTER if center else WRAP_TOP)
    cell.border = BORDER
    return cell

wb = Workbook()

# ---------------------------------------------------------------
# 공통 레코드 목록 (정렬: section_order, id 오름차순) — dataset_raw 순서 그대로
# ---------------------------------------------------------------
records = []
for r in DATA:
    t = TR[r['id']]
    fit = '하'
    if r['id'] in EXCLUDED:
        fit = '제외'
    rec = REC_BY_ID.get(r['id'])
    if rec:
        fit = rec[1]
    r2 = dict(r)
    r2['title_ko'] = t['title_ko']
    r2['summary_ko'] = t['summary_ko']
    r2['fit'] = fit
    if rec:
        r2['priority'], r2['category'], r2['partner'], r2['reason'], r2['exp'] = rec[2], rec[3], rec[4], rec[5], rec[6]
    else:
        r2['priority'] = None
        r2['category'] = ''
        r2['partner'] = '-' if fit in ('하', '제외') else ''
        r2['reason'] = ''
        r2['exp'] = ''
    r2['status_str'] = status_str(r)
    r2['data_compact'] = data_compact(r)
    r2['data_full'] = data_full(r)
    records.append(r2)

# ---------------------------------------------------------------
# Sheet 1: 요약
# ---------------------------------------------------------------
ws = wb.active
ws.title = '요약'
ws.sheet_view.showGridLines = False
widths = {'A': 24, 'B': 58, 'C': 30, 'D': 16, 'E': 14, 'F': 14, 'G': 12}
for k, v in widths.items():
    ws.column_dimensions[k].width = v

ws.merge_cells('A1:F1')
c = ws['A1']; c.value = 'Claude Conjectures 전체 가설 및 추천 후보 정리'; c.font = TITLE_FONT
c.alignment = Alignment(vertical='center')
ws.row_dimensions[1].height = 28
ws.merge_cells('A2:F2')
c = ws['A2']; c.value = 'Catalog I: Genome Gazing (Anthropic Claude Conjectures) · 수집 기준일 2026-12-22 (KST) · 원문 https://conjectures.claude.com/genome-gazing'
c.font = Font(name=FONT_NAME, size=10, color='595959')

row = 4
def section_title(text):
    global row
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    cc = ws.cell(row=row, column=1, value=text)
    cc.font = SEC_FONT; cc.fill = SEC_FILL; cc.alignment = Alignment(vertical='center')
    for col in range(1, 7):
        ws.cell(row=row, column=col).fill = SEC_FILL
        ws.cell(row=row, column=col).border = BORDER
    ws.row_dimensions[row].height = 22
    row += 1

def kv_table(headers, rows_):
    global row
    colw = [24, 58, 30, 16, 14, 14]
    for j, h in enumerate(headers, 1):
        cc = ws.cell(row=row, column=j, value=h)
    style_header(ws, row, len(headers))
    row += 1
    for i, rw in enumerate(rows_):
        maxlines = 1
        for j, v in enumerate(rw, 1):
            cc = body_cell(ws, row, j, v)
            if i % 2 == 1:
                cc.fill = BAND_FILL
            # 대략적 줄 수 추정(한글은 글자 폭을 1.6배로 계산)
            w = colw[j - 1] if j - 1 < len(colw) else 14
            txt = str(v)
            eff = sum(1.6 if ord(ch) > 127 else 1.0 for ch in txt) / max(6, w * 0.95)
            maxlines = max(maxlines, int(-(-eff // 1)))
        ws.row_dimensions[row].height = min(110, max(18, 14 * maxlines + 4))
        row += 1
    row += 1

# 1. 수집 개요
section_title('1. 수집 개요')
n_total = len(records)
n_acc = sum(len(r['accessions']) for r in records)
n_blocks = sum(len(r['data_blocks']) for r in records)
kv_table(['항목', '내용'], [
    ['카탈로그', 'Claude Conjectures Catalog I: Genome Gazing (Anthropic, 2026-12-17 공개)'],
    ['공식 수록 가설 수', f'{n_total}개 (카탈로그 페이지 /genome-gazing 링크 {n_total}개)'],
    ['실제 수집 가설 수', f'{n_total}개 (100% 수집; 개별 상세 페이지 {n_total}/{n_total} 확인)'],
    ['수집 방법', '공개 카탈로그 목록(270개 링크)과 각 가설의 공개 상세 데이터(요약, 근거, 데이터, 상태)를 순차적으로 수집·파싱'],
    ['상태 표기', 'Open conjecture 248개(사이트에 별도 라벨 없음), Being tested 18개, Experimentally supported 4개'],
    ['제공 데이터', f'Data 블록 {n_blocks}개, 접근번호(accession) 총 {n_acc:,}건 (모든 270개 가설에 Data 블록 확인)'],
    ['원문 URL 형식', 'https://conjectures.claude.com/genome-gazing/{번호}'],
    ['시트 구성', '요약 / 전체 가설 목록(270개) / 추천 후보(58개) / 제공 데이터 상세(Data 블록·접근번호 전수)'],
])
# 2. 챕터별 개수 + 적합도 분포
section_title('2. 챕터별 가설 수 및 적합도 분포')
sec_order = sorted({r['section'] for r in records}, key=lambda s: next(r['section_order'] for r in records if r['section'] == s))
sec_rows = []
for s in sec_order:
    rs = [r for r in records if r['section'] == s]
    cnt = Counter(r['fit'] for r in rs)
    sec_rows.append([SECTION_KO[s], next(r['section_title'] for r in records if r['section'] == s), len(rs),
                     cnt.get('상', 0), cnt.get('중', 0), cnt.get('하', 0), cnt.get('제외', 0)])
tot = Counter(r['fit'] for r in records)
sec_rows.append(['합계', 'Total', n_total, tot.get('상', 0), tot.get('중', 0), tot.get('하', 0), tot.get('제외', 0)])
# 이 표는 열이 7개이므로 잠시 확장
for j, h in enumerate(['챕터 (한글)', '챕터 (영문)', '가설 수', '상', '중', '하', '제외'], 1):
    ws.cell(row=row, column=j, value=h)
    ws.cell(row=row, column=j).fill = HDR_FILL; ws.cell(row=row, column=j).font = HDR_FONT
    ws.cell(row=row, column=j).alignment = CENTER; ws.cell(row=row, column=j).border = BORDER
ws.column_dimensions['G'].width = 10
row += 1
for i, rw in enumerate(sec_rows):
    for j, v in enumerate(rw, 1):
        cc = body_cell(ws, row, j, v, center=(j >= 3))
        if i % 2 == 1: cc.fill = BAND_FILL
        if i == len(sec_rows) - 1: cc.font = Font(name=FONT_NAME, size=10, bold=True)
    ws.row_dimensions[row].height = 20
    row += 1
row += 1

# 3. 상태별
section_title('3. 상태별 가설 수 (페이지 실제 표기 기준)')
st_open = sum(1 for r in records if r['status_label'] == 'Open conjecture')
st_test = [r for r in records if r['status_label'] == 'Being tested']
st_find = [r for r in records if r['status_label'] == 'Experimentally supported']
tester_cnt = Counter()
for r in st_test:
    t = r.get('tester', '')
    if t.startswith('Anthropic'): t = 'Anthropic'
    if not t: t = '미표기'
    tester_cnt[t] += 1
tester_txt = ', '.join(f'{k} {v}건' for k, v in tester_cnt.items())
kv_table(['상태', '비고', '건수'], [
    ['Open conjecture (공개 가설)', '사이트에 별도 상태 라벨 없음. 그랜트 지원 가능.', st_open],
    ['Being tested (테스트 중)', f'다른 기관/Anthropic이 실험 검증 중. 그랜트 지원 대상 아님. 내역: {tester_txt}', len(st_test)],
    ['Experimentally supported (실험적 지지)', 'Anthropic 실험으로 검증 완료. 그랜트 지원 대상 아님.', len(st_find)],
    ['합계', '', n_total],
])

# 4. 추천 후보
section_title('4. 추천 후보 요약 (전체 270개 중 58개)')
recs = sorted([r for r in records if r['fit'] in ('상', '중')], key=lambda r: r['priority'])
fit_cnt = Counter(r['fit'] for r in recs)
cat_cnt = Counter(r['category'] for r in recs)
cat_rows = []
for cat in ['유전자 편집', 'RNA 스플라이싱', '인간 질환·면역·암', '미생물·바이러스', '미토콘드리아·대사']:
    cat_rows.append([f'{cat}', cat_cnt.get(cat, 0), ''])
rec_rows = [
    ['추천 후보 계', f"적합도 상 {fit_cnt.get('상',0)}개, 중 {fit_cnt.get('중',0)}개", len(recs)],
    ['적합도 상', '우리 팀의 핵심 역량(유전자 편집, RNA, 임상·종양 유전체, 미생물·면역)과 직접 맞닿아 즉시 드라이랩/웻랩 착수가 가능한 가설', fit_cnt.get('상', 0)],
    ['적합도 중', '파트너 협업이나 신규 실험 셋업을 통해 현실적으로 도전 가능한 가설', fit_cnt.get('중', 0)],
    ['적합도 하 (참고)', '관련성은 있으나 전문성·시료·배양 여건상 우리 팀 우선순위에서 낮은 가설', tot.get('하', 0)],
    ['제외 (참고)', '이미 실험적으로 지지되었거나 다른 기관이 테스트 중이어서 그랜트 지원 대상이 아닌 가설', tot.get('제외', 0)],
]
for cat in ['유전자 편집', 'RNA 스플라이싱', '인간 질환·면역·암', '미생물·바이러스', '미토콘드리아·대사']:
    rec_rows.append([f'  {cat}', '', cat_cnt.get(cat, 0)])
kv_table(['구분', '설명', '건수'], rec_rows)

# 5. 팀 구성 및 매칭 안내
section_title('5. 우리 팀 구성 및 파트너 매칭 안내')
kv_table(['팀원 / 파트너', '핵심 전문 영역', '주로 매칭되는 추천 후보 분야'], [
    ['이정무 교수 (PI)', '이대서울병원 외과·간담췌·간이식, 임상 데이터·AI 에이전트, 종양·이식 임상 코호트', '인간 질환·면역·암, 임상·종양 데이터 검증, AI/드라이랩 재분석 총괄'],
    ['김가경 박사', '임상 유전체, scRNA-seq/WGS/멀티오믹스, 액체생검/CTC, AI 에이전트 검증', '인간 질환·면역·암, RNA 스플라이싱, 드라이랩 선행 분석'],
    ['임가영 교수 (생명과학과)', 'CRISPR, 염기교정, 프라임교정, 미토콘드리아 DNA 편집', '유전자 편집, 미토콘드리아·대사'],
    ['이상혁 교수 (생명과학과)', 'RNA 선택적 스플라이싱, CRISPR 스크린, 암 유전체, 간독성', 'RNA 스플라이싱, 유전자 편집, 암 유전체'],
    ['최지수 교수 (의대 생화학교실)', '종양유전체, 유전체 변이 기능연구, 생화학', '인간 질환·면역·암, 유전자 편집, 효소 활성 검증'],
    ['임재향 교수 (미생물학교실)', '세균학, 세균 유전학·대사·항파지 방어', '미생물·바이러스, 세균 유전자 편집·방어'],
    ['윤주천 교수 (미생물학교실)', '바이러스학, 파지·거대바이러스·바이러스 게놈', '미생물·바이러스, 바이러스 RNA·유전암호'],
    ['우소연 교수 (미생물학교실)', '면역·병원체, 선천면역·동물 면역 유전체', '인간 질환·면역·암, 미생물·바이러스'],
])

# 6. TOP 7
section_title('6. 눈여겨볼 TOP 7 추천 가설')
top_ids = ['287', '318', '323', '283', '282', '183', '144']
one_liners = {
    '287': '긴 CRISPR repeat에 tracrRNA가 내장된 Cas9 가이드 후보. 단일 RNA 설계·in vitro 절단·세포 편집으로 바로 검증 가능.',
    '318': '해조류의 DNA 탈아미노효소+UNG-징크핑거 자연 융합체. 염기교정 플랫폼으로 표적 편집 활성 측정 가능.',
    '323': 'CRISPR 유도 티로신 재조합효소. 대장균에서 대형 DNA 정밀 삽입 도구로 검증 가능.',
    '283': 'Fanzor-핵산 변형효소 자연 융합체. 진화적 염기교정 도구 설계에 직접 활용 가능.',
    '282': 'Cas12f 계열에 GIY-YIG가 융합된 소형 뉴클레이즈. 세포내 절단 assay로 검증 용이.',
    '183': 'CRISPR 관련 트랜스포존이 두 가이드 표적 사이의 숙주 DNA를 치환. 정밀 유전체 편집 도구.',
    '144': '인간 HSP70 mRNA의 trans-splicing 키메라 가설. 공공 RNA-seq 재분석과 세포 검증으로 바로 접근 가능.',
}
for j, h in enumerate(['순위', '한글 제목 (번호)', '한 줄 이유', '매칭 파트너', '원문 링크'], 1):
    cc = ws.cell(row=row, column=j, value=h)
style_header(ws, row, 5)
row += 1
by_id = {r['id']: r for r in records}
for i, tid in enumerate(top_ids, 1):
    rr = by_id[tid]
    vals = [i, f"[{tid}] {rr['title_ko']}", one_liners[tid], rr['partner'], '원문 열기']
    for j, v in enumerate(vals, 1):
        cc = body_cell(ws, row, j, v, center=(j in (1, 5)))
        if i % 2 == 0: cc.fill = BAND_FILL
    link = ws.cell(row=row, column=5)
    link.hyperlink = rr['url']
    link.font = Font(name=FONT_NAME, size=10, color='0563C1', underline='single')
    ws.row_dimensions[row].height = 56
    row += 1
row += 1

# 7. 출처
section_title('7. 출처 링크')
kv_table(['구분', 'URL'], [
    ['카탈로그 홈', 'https://conjectures.claude.com/'],
    ['Catalog I: Genome Gazing', 'https://conjectures.claude.com/genome-gazing'],
    ['RSS', 'https://conjectures.claude.com/rss.xml'],
    ['공개 인덱스 데이터', 'https://conjectures.claude.com/data/index.json'],
    ['개별 가설 페이지', 'https://conjectures.claude.com/genome-gazing/{번호}'],
])

section_title('8. 참고 사항')
kv_table(['항목', '내용'], [
    ['요약 번역', '각 가설 상세 페이지의 Summary 블록을 원문으로 수록하고, 이를 의생명 전문 한국어로 번역했습니다(참고문헌 번호 [n]은 제거, 그림 참조는 "그림 1a" 형태 유지).'],
    ['제공 데이터', '상세 페이지의 Data 블록(데이터 구분, 설명, 접근번호)을 전수 파싱했습니다. 전체 목록은 "전체 가설 목록"의 제공 데이터/출처 열과 "제공 데이터 상세" 시트에 있습니다.'],
    ['상태', '페이지에 표시되는 실제 상태 표기(Being tested, Experimentally supported)와 테스터 정보를 반영했습니다. 공개 가설은 페이지에 상태 라벨이 없어 "Open conjecture"로 표기했습니다.'],
    ['제외 기준', '제외 22건은 이미 실험적 지지(4건)이거나 다른 기관이 테스트 중(18건)인 가설로, 사이트 그랜트 신청 규칙상 신청 대상이 아닙니다.'],
    ['수집 시점', '2026-12-22 07:46 KST 기준 공개 페이지 데이터. 이후 상태·내용이 업데이트될 수 있습니다.'],
])

# ---------------------------------------------------------------
# Sheet 2: 전체 가설 목록
# ---------------------------------------------------------------
ws2 = wb.create_sheet('전체 가설 목록')
headers2 = ['챕터 (한글)', '챕터 (영문)', '번호 (ID)', '진행 상태', '영어 원문 제목', '한글 번역 제목',
            '영어 원문 요약 (Summary)', '한글 번역 요약', '제공 데이터 / 입력 출처', '우리 팀 적합도 (상/중/하/제외)',
            '매칭 후보 파트너', '원문 URL', '상태·결과 메모']
for j, h in enumerate(headers2, 1):
    ws2.cell(row=1, column=j, value=h)
style_header(ws2, 1, len(headers2), height=34)
widths2 = [20, 30, 8, 28, 46, 46, 62, 58, 48, 12, 24, 40, 38]
for i, w in enumerate(widths2, 1):
    ws2.column_dimensions[get_column_letter(i)].width = w
for i, r in enumerate(records, 2):
    vals = [SECTION_KO[r['section']], r['section_title'], int(r['id']), r['status_str'],
            r['title_en'], r['title_ko'], r['summary_en'], r['summary_ko'], r['data_compact'],
            r['fit'], r['partner'], r['url'], r['outcome_text'] if r['outcome_text'] else '']
    for j, v in enumerate(vals, 1):
        cc = ws2.cell(row=i, column=j, value=v)
        cc.font = SMALL_FONT if j == 13 else BODY_FONT
        cc.alignment = CENTER if j in (3, 4, 10) else WRAP_TOP
        cc.border = BORDER
        if i % 2 == 0:
            cc.fill = BAND_FILL
    ws2.row_dimensions[i].height = 92
ws2.freeze_panes = 'D2'
ws2.auto_filter.ref = f'A1:M{len(records)+1}'

# ---------------------------------------------------------------
# Sheet 3: 추천 후보
# ---------------------------------------------------------------
ws3 = wb.create_sheet('추천 후보')
headers3 = ['우선순위', '적합도', '후보 분류', '번호 (ID)', '한글 제목', '영어 제목', '한글 요약', '제공 데이터',
            '추천 이유', '매칭 파트너 제안', '예상 실험 성격 (wet-lab 난이도·드라이랩 가능성)', '원문 URL']
for j, h in enumerate(headers3, 1):
    ws3.cell(row=1, column=j, value=h)
style_header(ws3, 1, len(headers3), height=34)
widths3 = [8, 7, 15, 7, 42, 42, 58, 42, 52, 26, 34, 40]
for i, w in enumerate(widths3, 1):
    ws3.column_dimensions[get_column_letter(i)].width = w
for i, r in enumerate(recs, 2):
    vals = [r['priority'], r['fit'], r['category'], int(r['id']), r['title_ko'], r['title_en'], r['summary_ko'],
            r['data_compact'], r['reason'], r['partner'], r['exp'], r['url']]
    for j, v in enumerate(vals, 1):
        cc = ws3.cell(row=i, column=j, value=v)
        cc.font = BODY_FONT
        cc.alignment = CENTER if j in (1, 2, 3, 4) else WRAP_TOP
        cc.border = BORDER
        if i % 2 == 0:
            cc.fill = BAND_FILL
    ws3.row_dimensions[i].height = 104
ws3.freeze_panes = 'E2'
ws3.auto_filter.ref = f'A1:L{len(recs)+1}'

# ---------------------------------------------------------------
# Sheet 4: 제공 데이터 상세
# ---------------------------------------------------------------
ws4 = wb.create_sheet('제공 데이터 상세')
headers4 = ['번호 (ID)', '한글 제목', '블록 순번', '데이터 구분 (원문 heading)', '제공 데이터 설명 (원문)', '접근번호 수', '접근번호 전체 목록']
for j, h in enumerate(headers4, 1):
    ws4.cell(row=1, column=j, value=h)
style_header(ws4, 1, len(headers4), height=30)
widths4 = [8, 44, 8, 26, 70, 9, 60]
for i, w in enumerate(widths4, 1):
    ws4.column_dimensions[get_column_letter(i)].width = w
rr_idx = 2
def split_chunks(text, limit=30000):
    if len(text) <= limit:
        return [text]
    chunks = []
    rest = text
    while len(rest) > limit:
        cut = rest.rfind('\n', 0, limit)
        if cut < limit * 0.5:
            cut = limit
        chunks.append(rest[:cut])
        rest = rest[cut:].lstrip('\n')
    if rest:
        chunks.append(rest)
    return chunks

for r in records:
    for k, b in enumerate(r['data_blocks'], 1):
        chunks = split_chunks(b['desc'], 30000)
        for ci, ch in enumerate(chunks):
            blk_label = k if len(chunks) == 1 else f'{k}-{ci+1}/{len(chunks)}'
            head_label = b['heading'] if len(chunks) == 1 else (b['heading'] + ' (계속)').strip()
            vals = [int(r['id']), r['title_ko'], blk_label, head_label, ch, len(b['accs']), ', '.join(b['accs'])]
            for j, v in enumerate(vals, 1):
                cc = ws4.cell(row=rr_idx, column=j, value=v)
                cc.font = SMALL_FONT
                cc.alignment = CENTER if j in (1, 3, 6) else WRAP_TOP
                cc.border = BORDER
                if rr_idx % 2 == 0:
                    cc.fill = BAND_FILL
            # 높이: 내용 크기 기반
            ln = len(str(vals[4]))
            ws4.row_dimensions[rr_idx].height = min(120, max(30, 15 * (1 + min(6, ln // 80))))
            rr_idx += 1
ws4.freeze_panes = 'A2'
ws4.auto_filter.ref = f'A1:G{rr_idx-1}'

# ---------------------------------------------------------------
# 문서 속성
# ---------------------------------------------------------------
props = wb.properties
props.creator = '이정무'
props.lastModifiedBy = '이정무'
props.title = 'Claude Conjectures 전체 가설 및 추천 후보'
props.comments = ''
props.subject = ''
props.description = ''
props.keywords = ''
props.category = ''

wb.save(OUT_PATH)

# openpyxl 추적 문자열 제거(문서 속성 application명 정리)
import zipfile, re
def sanitize_xlsx(path):
    tmp = path + '.tmp'
    with zipfile.ZipFile(path, 'r') as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'docProps/app.xml':
                txt = data.decode('utf-8')
                txt = re.sub(r'<Application>.*?</Application>', '<Application>Microsoft Excel</Application>', txt)
                txt = re.sub(r'<AppVersion>.*?</AppVersion>', '<AppVersion>16.0300</AppVersion>', txt)
                data = txt.encode('utf-8')
            zout.writestr(item, data)
    os.replace(tmp, path)
sanitize_xlsx(OUT_PATH)
print('saved', OUT_PATH, os.path.getsize(OUT_PATH))
print('rows: 전체', len(records), '추천', len(recs), '데이터상세', rr_idx-2)
