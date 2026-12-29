# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 가리거나 대체한 항목은 개인 폴더 경로.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
11명 문서목록 중복검사 — STEP 2~4
STEP 2: 판정용 보조컬럼(_TITLE_NORM/_URL_NORM/_NATION_NORM/_YEAR) — 원본 컬럼 불변
STEP 3: 다기준 탐지 DUP_URL / DUP_TITLE_EXACT / DUP_TITLE_FUZZY / DUP_COMPOSITE
        + 통합 DUP_CLUSTER(전이적 union) + DUP_ANY
STEP 4: 한 시트 + 기준별 컬럼, 클러스터별 정렬·교차음영, 요약 시트
입력: STEP1이 만든 통합마스터_*.xlsx (가장 최근 것)
"""
import sys, io, os, re, glob, datetime
from difflib import SequenceMatcher
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
import pandas as pd
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter

DL = "data"
FUZZY_TH = 0.85

# --- 입력: 가장 최근 통합마스터 ---
cands = sorted(glob.glob(os.path.join(DL, "통합마스터_*.xlsx")))
assert cands, "통합마스터_*.xlsx 없음 — STEP1 먼저"
SRC = cands[-1]
print("입력 마스터:", os.path.basename(SRC))
df = pd.read_excel(SRC, sheet_name=0)
n = len(df)
print("행수:", n)

# ================= STEP 2: 보조컬럼(원본 불변) =================
def norm_title(x):
    if pd.isna(x): return ""
    s = str(x).lower().strip()
    s = re.sub(r"[^\w\s]", " ", s, flags=re.UNICODE)  # 구두점 제거
    s = re.sub(r"\s+", " ", s).strip()
    return s

def norm_url(x):
    if pd.isna(x): return ""
    s = str(x).strip().lower()
    s = re.sub(r"^https?://", "", s)
    s = re.sub(r"^www\.", "", s)
    s = s.rstrip("/")
    return s

def norm_nation(x):
    return "" if pd.isna(x) else str(x).strip().lower()

def get_year(x):
    if pd.isna(x): return ""
    m = re.search(r"(19|20)\d{2}", str(x))
    return m.group(0) if m else ""

df['_TITLE_NORM']  = df['TITLE'].map(norm_title)
df['_URL_PDF']     = df['PDF_URL'].map(norm_url)
df['_URL_SRC']     = df['SOURCE_URL'].map(norm_url)
df['_NATION_NORM'] = df['NATION'].map(norm_nation)
df['_YEAR']        = df['ANNOUNCEMENT_DATE'].map(get_year)

# ================= STEP 3: 다기준 탐지 =================
# 각 기준: key -> 그룹ID (2개 이상 묶인 것만 라벨링)
def group_by_key(keys, prefix, valid=lambda k: bool(k)):
    from collections import defaultdict
    buckets = defaultdict(list)
    for i, k in enumerate(keys):
        if valid(k):
            buckets[k].append(i)
    labels = [""]*len(keys)
    gid = 0
    # 정렬로 안정적 번호
    for k in sorted(buckets):
        idxs = buckets[k]
        if len(idxs) >= 2:
            gid += 1
            tag = f"{prefix}-{gid:03d}"
            for i in idxs:
                labels[i] = tag
    return labels, gid

# --- 비(非)URL 자리표시 값 판정: 진짜 URL은 점(.)이 있고 공백이 없음 ---
_URL_JUNK = {"non accept","non-accept","nonaccept","na","n/a","none","없음","-","x",
             "no","null","tbd","해당없음","미상","unknown"}
def is_real_url(k):
    if not k: return False
    if k in _URL_JUNK: return False
    if " " in k: return False        # "non accept" 등 공백 포함 = 링크 아님
    if "." not in k: return False     # 도메인 점 없음 = 링크 아님
    return True

# 1) URL: PDF 또는 SOURCE 정규화 동일 (진짜 URL만). PDF 우선, 없으면 SOURCE.
url_key = []
for p, s in zip(df['_URL_PDF'], df['_URL_SRC']):
    cand = p if is_real_url(p) else (s if is_real_url(s) else "")
    url_key.append(cand)
dup_url, ng_url = group_by_key(url_key, "U", valid=is_real_url)

# 2) 제목 완전일치(정규화) — 같은 국가 안에서만 (제목|국가)
texact_key = [f"{t}|{na}" if len(t) >= 3 else "" for t, na in
              zip(df['_TITLE_NORM'], df['_NATION_NORM'])]
dup_texact, ng_texact = group_by_key(texact_key, "T",
                                     valid=lambda k: bool(k) and len(k.split("|")[0]) >= 3)

# 3) 제목 퍼지: 국가로 블로킹, 유사도>=TH 이면 union
parent = list(range(n))
def find(a):
    while parent[a]!=a:
        parent[a]=parent[parent[a]]; a=parent[a]
    return a
def union(a,b):
    ra,rb=find(a),find(b)
    if ra!=rb: parent[ra]=rb

from collections import defaultdict
by_nation = defaultdict(list)
for i,nat in enumerate(df['_NATION_NORM']):
    by_nation[nat].append(i)
fuzzy_pairs = 0
for nat, idxs in by_nation.items():
    titles = [df['_TITLE_NORM'].iloc[i] for i in idxs]
    for a in range(len(idxs)):
        ta = titles[a]
        if len(ta) < 3: continue
        for b in range(a+1, len(idxs)):
            tb = titles[b]
            if len(tb) < 3: continue
            # 빠른 컷: 길이차 큰 건 스킵
            if abs(len(ta)-len(tb)) > max(len(ta),len(tb))*0.4: continue
            r = SequenceMatcher(None, ta, tb).ratio()
            if r >= FUZZY_TH:
                union(idxs[a], idxs[b]); fuzzy_pairs += 1
# 퍼지 그룹 라벨
comp = defaultdict(list)
for i in range(n): comp[find(i)].append(i)
dup_fuzzy = [""]*n; gidf=0
for root in sorted(comp, key=lambda r: min(comp[r])):
    idxs = comp[root]
    if len(idxs) >= 2:
        gidf += 1
        for i in idxs: dup_fuzzy[i] = f"F-{gidf:03d}"

# 4) 제목+국가+연도 조합
comp_key = [f"{t}|{na}|{y}" if t else "" for t,na,y in
            zip(df['_TITLE_NORM'], df['_NATION_NORM'], df['_YEAR'])]
dup_comp, ng_comp = group_by_key(comp_key, "C", valid=lambda k: len(k.split("|")[0])>=3)

df['DUP_URL']         = dup_url
df['DUP_TITLE_EXACT'] = dup_texact
df['DUP_TITLE_FUZZY'] = dup_fuzzy
df['DUP_COMPOSITE']   = dup_comp

# 통합 클러스터: 어느 기준으로든 같은 그룹ID면 union
parent2 = list(range(n))
def find2(a):
    while parent2[a]!=a:
        parent2[a]=parent2[parent2[a]]; a=parent2[a]
    return a
def union2(a,b):
    ra,rb=find2(a),find2(b)
    if ra!=rb: parent2[ra]=rb
for col in ['DUP_URL','DUP_TITLE_EXACT','DUP_TITLE_FUZZY','DUP_COMPOSITE']:
    grp = defaultdict(list)
    for i,v in enumerate(df[col]):
        if v: grp[v].append(i)
    for v, idxs in grp.items():
        for j in idxs[1:]:
            union2(idxs[0], j)
comp2 = defaultdict(list)
for i in range(n): comp2[find2(i)].append(i)
cluster = [""]*n; gidc=0
# 클러스터ID: 첫 등장 순서로 번호
for root in sorted(comp2, key=lambda r: min(comp2[r])):
    idxs = comp2[root]
    if len(idxs) >= 2:
        gidc += 1
        for i in idxs: cluster[i] = f"CL-{gidc:03d}"
df['DUP_CLUSTER'] = cluster
df['DUP_ANY'] = df[['DUP_URL','DUP_TITLE_EXACT','DUP_TITLE_FUZZY','DUP_COMPOSITE']].apply(
    lambda r: "Y" if any(v for v in r) else "", axis=1)
df['삭제여부'] = ""

print("\n=== STEP 3 탐지 결과 ===")
print(f"  DUP_URL 그룹수         : {ng_url}")
print(f"  DUP_TITLE_EXACT 그룹수 : {ng_texact}")
print(f"  DUP_TITLE_FUZZY 그룹수 : {gidf}  (유사쌍 {fuzzy_pairs}건, 임계 {FUZZY_TH})")
print(f"  DUP_COMPOSITE 그룹수   : {ng_comp}")
print(f"  통합 DUP_CLUSTER 수    : {gidc}")
print(f"  DUP_ANY(중복의심) 행수 : {(df['DUP_ANY']=='Y').sum()} / {n}")

# ================= STEP 4: 출력 =================
# 정렬: 클러스터 있는 행 먼저(클러스터ID 순), 없는 행 뒤로(원순서)
df['_sortkey'] = df['DUP_CLUSTER'].map(lambda x: (0, x) if x else (1, ""))
df = df.sort_values(by=['_sortkey'], kind='stable').reset_index(drop=True)

ORIG = ['SOURCE_SITE','Students','NATION','TITLE','ORGANIZATION','English ?',
        'ANNOUNCEMENT_DATE','(IF) repealed date','still effective?','PDF_URL','SOURCE_URL']
TRACK = ['_SOURCE_FILE','_ORIG_ROW']
FLAGS = ['DUP_CLUSTER','DUP_URL','DUP_TITLE_EXACT','DUP_TITLE_FUZZY','DUP_COMPOSITE','DUP_ANY','삭제여부']
final_cols = ORIG + TRACK + FLAGS
main = df[final_cols].copy()

# 요약: 원생 겹침 매트릭스(클러스터 기준)
rows_by_cluster = df[df['DUP_CLUSTER']!=""].groupby('DUP_CLUSTER')
summ = []
for cid, g in rows_by_cluster:
    studs = sorted(set(str(s).strip() for s in g['Students']))
    summ.append({
        'CLUSTER': cid,
        '행수': len(g),
        '원생수': len(studs),
        '원생들': ", ".join(studs),
        '대표제목': str(g['TITLE'].iloc[0])[:60],
        '국가': ", ".join(sorted(set(str(x) for x in g['NATION']))),
    })
summ_df = pd.DataFrame(summ)

ts = datetime.datetime.now().strftime("%y%m%d_%H%M%S")
out_path = os.path.join(DL, f"중복후보_{ts}.xlsx")
with pd.ExcelWriter(out_path, engine='openpyxl') as xw:
    main.to_excel(xw, index=False, sheet_name="중복후보")
    (summ_df if len(summ_df) else pd.DataFrame([{"안내":"중복의심 클러스터 없음"}])
     ).to_excel(xw, index=False, sheet_name="요약")

# 색칠: 클러스터별 교차 음영
from openpyxl import load_workbook
wb = load_workbook(out_path)
ws = wb["중복후보"]
fills = [PatternFill("solid", fgColor="FFF3E0"), PatternFill("solid", fgColor="E3F2FD")]
cl_col = final_cols.index('DUP_CLUSTER') + 1
last_cl=None; band=-1
for r in range(2, ws.max_row+1):
    cl = ws.cell(row=r, column=cl_col).value
    if not cl: continue
    if cl != last_cl:
        band = (band+1)%2; last_cl=cl
    for c in range(1, len(final_cols)+1):
        ws.cell(row=r, column=c).fill = fills[band]
# 헤더 볼드
for c in range(1, len(final_cols)+1):
    ws.cell(row=1, column=c).font = Font(bold=True)
ws.freeze_panes = "A2"
wb.save(out_path)

print(f"\n저장: {out_path}")
print(f"  중복후보 시트: {main.shape[0]}행 x {main.shape[1]}열")
print(f"  요약 시트: 클러스터 {len(summ_df)}개")
