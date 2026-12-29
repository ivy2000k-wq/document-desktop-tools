# -*- coding: utf-8 -*-
# [공개판] 보안 마스킹: 가리거나 대체한 항목은 개인 폴더 경로.
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
2차 중복 재검출 — 1차(dedup_detect_step234.py)가 놓쳤을 중복을 단독행에서 더 넓게 탐지.

원칙:
- 원본 `중복처리완료_*.xlsx`는 읽기 전용. 결과는 새 파일로만 저장.
- 1차에서 이미 클러스터로 잡혀 사용자가 판정한 행(DUP_CLUSTER 있음)은 재검출 대상에서 제외.
- 자동 삭제·판정 없음. recall 우선으로 후보만 넓게 뽑아 사람이 검토.

1차가 놓친 구멍 정조준:
- 국가 블로킹 제거(국제문서 국가 흩어짐 대응)
- 토큰집합 유사도(어순/부제/약어 변형) — rapidfuzz 없으면 difflib 폴백
- URL 정확일치 + ORG+연도 보조신호
"""
import sys, io, os, re, glob, datetime
from collections import defaultdict
from difflib import SequenceMatcher
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font

DL = "data"
TITLE_TH = 0.90          # 제목 token_sort 유사도 임계 (국가명 차이 반영되므로 높게)
ORG_BOOST_TH = 0.70      # ORG+연도 일치 시 제목 보조 임계
VS_KEPT_TH = 0.90        # 173 대표문서와 겹침 리포트용

# 국제문서 마커: 이게 제목에 있으면 국가 다르거나 공란이어도 교차 비교 허용
_INTL = re.compile(r"\b(oecd|unesco|bletchley|hiroshima|\bg7\b|\bg20\b|council of europe|"
                   r"united nations|\bun\b|international|global|santiago|seoul declaration|"
                   r"framework convention|european union|\beu\b)\b")
# 도메인 보편 토큰(변별력 없음) — 교차국가 매칭 판단에서 제외
GENERIC = {"artificial","intelligence","national","strategy","regulation","act","framework",
           "policy","guidelines","law","ethics","governance","plan","draft","use","on",
           "recommendation","recommendations","ai","the","for","and"}

try:
    from rapidfuzz.fuzz import token_sort_ratio as _rf
    def token_sort_ratio(a, b):
        return _rf(a, b) / 100.0
    print("유사도 엔진: rapidfuzz")
except ImportError:
    def token_sort_ratio(a, b):
        # 전체 토큰 유지 + 어순 정규화 (국가명 차이가 점수에 반영됨)
        sa = " ".join(sorted(a.split()))
        sb = " ".join(sorted(b.split()))
        return SequenceMatcher(None, sa, sb).ratio()
    print("유사도 엔진: difflib 폴백 (rapidfuzz 미설치)")

# --- 입력: 가장 최근 중복처리완료 ---
cands = sorted(glob.glob(os.path.join(DL, "중복처리완료_*.xlsx")))
assert cands, "중복처리완료_*.xlsx 없음"
SRC = cands[-1]
print("입력:", os.path.basename(SRC))
df = pd.read_excel(SRC, sheet_name=0)
df.columns = [str(c).strip() for c in df.columns]
n_all = len(df)

# 컬럼 유연 탐색
def col(*names):
    for nm in names:
        for c in df.columns:
            if c.strip().lower() == nm.strip().lower():
                return c
    return None
C_TITLE = col('TITLE'); C_NATION = col('NATION'); C_ORG = col('ORGANIZATION')
C_DATE = col('ANNOUNCEMENT_DATE'); C_PDF = col('PDF_URL'); C_SRC = col('SOURCE_URL')
C_STUD = col('Students'); C_CLUSTER = col('DUP_CLUSTER')
C_SFILE = col('_SOURCE_FILE'); C_OROW = col('_ORIG_ROW')
assert C_TITLE and C_CLUSTER, f"필수 컬럼 없음 TITLE={C_TITLE} CLUSTER={C_CLUSTER}"

cl = df[C_CLUSTER].fillna('').astype(str).str.strip()
reviewed = df[cl != ''].copy()      # 1차 완료(건드리지 않음) — VS_KEPT 대조용
target = df[cl == ''].copy()        # 2차 대상(729)
target_idx = list(target.index)
print(f"전체 {n_all}행 | 1차완료(제외) {len(reviewed)} | 2차대상 {len(target)}")

# ================= 정규화 =================
_ABBR = [
    (re.compile(r"\bai\b"), "artificial intelligence"),
    (re.compile(r"\bnat'?l\b"), "national"),
    (re.compile(r"\bgov'?t\b"), "government"),
]
def norm_title(x):
    if pd.isna(x): return ""
    s = str(x).lower().strip()
    s = re.sub(r"[^\w\s]", " ", s, flags=re.UNICODE)   # 구두점 제거
    s = re.sub(r"\s+", " ", s).strip()
    for pat, rep in _ABBR:
        s = pat.sub(rep, s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

_STOP = {"the","of","for","a","an","on","and","in","to","2024","2025","2026","2023","2022"}
def title_key(s):
    # 매칭키: 연도/불용어 제거한 토큰집합용 문자열
    toks = [t for t in s.split() if t not in _STOP]
    return " ".join(toks)

def norm_url(x):
    if pd.isna(x): return ""
    s = str(x).strip().lower()
    s = re.sub(r"^https?://", "", s)
    s = re.sub(r"^www\.", "", s)
    return s.rstrip("/")

_URL_JUNK = {"non accept","non-accept","nonaccept","na","n/a","none","없음","-","x",
             "no","null","tbd","해당없음","미상","unknown",""}
def is_real_url(k):
    if not k or k in _URL_JUNK: return False
    if " " in k: return False
    if "." not in k: return False
    return True

def get_year(x):
    if pd.isna(x): return ""
    m = re.search(r"(19|20)\d{2}", str(x))
    return m.group(0) if m else ""

def norm_org(x):
    if pd.isna(x): return ""
    s = str(x).lower()
    s = re.sub(r"[^\w\s]", " ", s)
    return re.sub(r"\s+", " ", s).strip()

for d in (target, reviewed):
    d['_TN']  = d[C_TITLE].map(norm_title)
    d['_TK']  = d['_TN'].map(title_key)
    d['_UP']  = d[C_PDF].map(norm_url) if C_PDF else ""
    d['_US']  = d[C_SRC].map(norm_url) if C_SRC else ""
    d['_ORG'] = d[C_ORG].map(norm_org) if C_ORG else ""
    d['_YR']  = d[C_DATE].map(get_year) if C_DATE else ""

# ================= STEP: 기준별 탐지 (729 내부) =================
ti = target_idx
pos = {idx: p for p, idx in enumerate(ti)}   # df인덱스 -> 배열위치
n = len(ti)
parent = list(range(n))
def find(a):
    while parent[a] != a:
        parent[a] = parent[parent[a]]; a = parent[a]
    return a
def union(a, b):
    ra, rb = find(a), find(b)
    if ra != rb: parent[ra] = rb

flag_url = [""]*n; flag_title = [""]*n; flag_org = [""]*n; sim_score = [0.0]*n

# 1) URL 정확일치
url_key = []
for idx in ti:
    p, s = target.at[idx,'_UP'], target.at[idx,'_US']
    url_key.append(p if is_real_url(p) else (s if is_real_url(s) else ""))
buck = defaultdict(list)
for a, k in enumerate(url_key):
    if is_real_url(k): buck[k].append(a)
for k, arr in buck.items():
    if len(arr) >= 2:
        for a in arr: flag_url[a] = "Y"
        for a in arr[1:]: union(arr[0], a)

# 국가/국제문서 게이팅: 국가 다르고 둘 다 채워졌으면 별개(단, 국제문서는 예외)
_NAT_ALIAS = {"south korea":"korea","republic of korea":"korea","korea, republic of":"korea",
              "united states of america":"united states","usa":"united states","us":"united states",
              "uk":"united kingdom","great britain":"united kingdom",
              "türkiye":"turkey","turkiye":"turkey","viet nam":"vietnam","czechia":"czech republic"}
def norm_nat(x):
    x = "" if str(x).strip().lower() in ("","nan","none") else str(x).strip().lower()
    return _NAT_ALIAS.get(x, x)
nations = [norm_nat(target.at[idx, C_NATION]) if C_NATION else "" for idx in ti]
titles_full = [target.at[idx, '_TN'] for idx in ti]
intl = [bool(_INTL.search(t)) for t in titles_full]
# 각 행의 변별 토큰(고유명사 후보 = generic 아닌 4자 이상)
disc_tok = [set(t for t in tt.split() if len(t) >= 4 and t not in GENERIC and not t.isdigit())
            for tt in titles_full]
def nation_ok(a, b):
    na, nb = nations[a], nations[b]
    if na and nb and na == nb:
        return True                      # 같은 국가(별칭 정규화 후)면 허용
    # 국가 다르거나 공란 → 제목에 공유 변별토큰(고유명) 있거나 국제문서일 때만 교차 허용
    if intl[a] or intl[b]:
        return True
    return bool(disc_tok[a] & disc_tok[b])

# 2) 제목 token_sort 유사도 — 공유 토큰 역색인으로 후보쌍 프루닝
keys = titles_full
tok_index = defaultdict(set)
for a, k in enumerate(keys):
    disc = [t for t in set(k.split()) if len(t) >= 4 and t not in GENERIC and not t.isdigit()]
    for t in (disc if disc else [t for t in k.split() if len(t) >= 4]):
        tok_index[t].add(a)   # 변별 토큰(국가/고유명) 기준으로만 후보 생성
cand_pairs = set()
for t, arr in tok_index.items():
    arr = sorted(arr)
    if len(arr) > 200:
        continue
    for i in range(len(arr)):
        for j in range(i+1, len(arr)):
            cand_pairs.add((arr[i], arr[j]))
print(f"제목 후보쌍: {len(cand_pairs)}")
for a, b in cand_pairs:
    ka, kb = keys[a], keys[b]
    if len(ka) < 3 or len(kb) < 3: continue
    if not nation_ok(a, b): continue
    r = token_sort_ratio(ka, kb)
    if r >= TITLE_TH:
        flag_title[a] = "Y"; flag_title[b] = "Y"
        sim_score[a] = max(sim_score[a], r); sim_score[b] = max(sim_score[b], r)
        union(a, b)

# 3) ORG+연도 (단독 트리거 아님 — 제목이 어느 정도 비슷할 때만 보조로 묶음)
oy_key = []
for idx in ti:
    o, y = target.at[idx,'_ORG'], target.at[idx,'_YR']
    oy_key.append(f"{o}|{y}" if (len(o) >= 4 and y) else "")
buck = defaultdict(list)
for a, k in enumerate(oy_key):
    if k: buck[k].append(a)
for k, arr in buck.items():
    if len(arr) < 2: continue
    for i in range(len(arr)):
        for j in range(i+1, len(arr)):
            a, b = arr[i], arr[j]
            if nation_ok(a, b) and token_sort_ratio(keys[a], keys[b]) >= ORG_BOOST_TH:
                flag_org[a] = "Y"; flag_org[b] = "Y"
                union(a, b)

# ================= 클러스터 라벨 =================
comp = defaultdict(list)
for a in range(n): comp[find(a)].append(a)
ncluster = [""]*n
gid = 0
for root in sorted(comp, key=lambda r: min(comp[r])):
    arr = comp[root]
    # 2개 이상 & 최소 한 기준이라도 걸린 것
    if len(arr) >= 2 and any(flag_url[a] or flag_title[a] or flag_org[a] for a in arr):
        gid += 1
        for a in arr: ncluster[a] = f"N-{gid:03d}"

# ================= VS_KEPT: 173 대표문서와 겹침 리포트(수정 아님) =================
kept_rows = list(reviewed.index)
kept_tok = defaultdict(set)
for r_ in kept_rows:
    for t in set(reviewed.at[r_,'_TK'].split()):
        if len(t) >= 4: kept_tok[t].add(r_)
kept_url = {}
for r_ in kept_rows:
    p, s = reviewed.at[r_,'_UP'], reviewed.at[r_,'_US']
    k = p if is_real_url(p) else (s if is_real_url(s) else "")
    if k: kept_url.setdefault(k, r_)
kept_nation = {r_: ("" if str(reviewed.at[r_, C_NATION]).strip().lower() in ("","nan","none")
                    else str(reviewed.at[r_, C_NATION]).strip().lower()) for r_ in kept_rows} if C_NATION else {}
vs_kept = [""]*n
for a, idx in enumerate(ti):
    hit = None
    if is_real_url(url_key[a]) and url_key[a] in kept_url:
        hit = kept_url[url_key[a]]
    else:
        ka = keys[a]
        cand = set()
        for t in set(ka.split()):
            if len(t) >= 4: cand |= kept_tok.get(t, set())
        best = 0.0
        for r_ in cand:
            # 국가 게이팅: 국제문서 아니고 국가 다르면 스킵
            if not intl[a] and nations[a] and kept_nation.get(r_) and nations[a] != kept_nation[r_]:
                continue
            r = token_sort_ratio(ka, reviewed.at[r_, '_TN'])
            if r > best: best, hit = r, r_
        if best < VS_KEPT_TH: hit = None
    if hit is not None:
        vs_kept[a] = f"{reviewed.at[hit, C_CLUSTER]} | {str(reviewed.at[hit, C_TITLE])[:45]}"

# ================= 결과 조립 =================
# 클러스터가 서로 다른 실제 국가를 섞으면 국가교차 = Y (검토 집중 대상)
cl_nations = defaultdict(set)
for a in range(n):
    if ncluster[a] and nations[a]:
        cl_nations[ncluster[a]].add(nations[a])
cross = ["Y" if len(cl_nations.get(ncluster[a], set())) >= 2 else "" for a in range(n)]

target = target.copy()
target['N_CLUSTER'] = ncluster
target['N_URL'] = flag_url
target['N_TITLE_TOKENSET'] = flag_title
target['N_ORG_YEAR'] = flag_org
target['_SIM_SCORE'] = [round(s, 3) if s else "" for s in sim_score]
target['_국가교차'] = cross
target['_VS_KEPT'] = vs_kept
target['판정'] = ""

hit_mask = (target['N_CLUSTER'] != "") | (target['_VS_KEPT'] != "")
hits = target[hit_mask].copy()

print("\n=== 2차 탐지 결과 ===")
print(f"  N_URL 걸린행         : {sum(1 for v in flag_url if v)}")
print(f"  N_TITLE_TOKENSET     : {sum(1 for v in flag_title if v)}")
print(f"  N_ORG_YEAR           : {sum(1 for v in flag_org if v)}")
print(f"  신규 클러스터 수     : {gid}")
print(f"  173과 겹침(리포트만) : {sum(1 for v in vs_kept if v)}")
print(f"  → 검토대상 행 합계   : {len(hits)} / 2차대상 {n}")

# 정렬: 신규 클러스터 먼저(라벨순), 그 다음 VS_KEPT만 걸린 행
hits['_sk'] = hits['N_CLUSTER'].map(lambda x: (0, x) if x else (1, ""))
hits = hits.sort_values('_sk', kind='stable').reset_index(drop=True)

ORIG = [c for c in [col('SOURCE_SITE'), col('비고(*=aipolicytracker)'), col('비고'),
        C_STUD, C_NATION, C_TITLE, C_ORG, col('English ?'), C_DATE,
        col('(IF) repealed date'), col('still effective?'), C_PDF, C_SRC,
        C_SFILE, C_OROW] if c]
NEW = ['N_CLUSTER','_국가교차','N_URL','N_TITLE_TOKENSET','N_ORG_YEAR','_SIM_SCORE','_VS_KEPT','판정']
final_cols = [c for c in ORIG if c in hits.columns] + NEW
main = hits[final_cols].copy()

# 요약(갈아엎을 2번 시트 내용)
summ = []
for cid, g in hits[hits['N_CLUSTER'] != ""].groupby('N_CLUSTER'):
    studs = sorted(set(str(s).strip() for s in g[C_STUD])) if C_STUD else []
    methods = []
    if (g['N_URL'] == "Y").any(): methods.append("URL")
    if (g['N_TITLE_TOKENSET'] == "Y").any(): methods.append("제목")
    if (g['N_ORG_YEAR'] == "Y").any(): methods.append("ORG+연도")
    scores = [s for s in g['_SIM_SCORE'] if isinstance(s, (int, float))]
    summ.append({
        'N_CLUSTER': cid, '행수': len(g),
        '국가교차': "Y" if (g['_국가교차'] == "Y").any() else "",
        '원생수': len(studs), '원생들': ", ".join(studs),
        '매칭방법': "+".join(methods),
        '최고유사도': max(scores) if scores else "",
        '대표제목': str(g[C_TITLE].iloc[0])[:60],
        '국가': ", ".join(sorted(set(str(x) for x in g[C_NATION]))) if C_NATION else "",
    })
summ_df = pd.DataFrame(summ)

ts = datetime.datetime.now().strftime("%y%m%d_%H%M%S")
out_path = os.path.join(DL, f"중복후보_2차_{ts}.xlsx")
with pd.ExcelWriter(out_path, engine='openpyxl') as xw:
    main.to_excel(xw, index=False, sheet_name="2차중복후보")
    (summ_df if len(summ_df) else pd.DataFrame([{"안내": "신규 중복의심 없음"}])
     ).to_excel(xw, index=False, sheet_name="요약")

# 색칠: 신규 클러스터 교차음영
wb = load_workbook(out_path)
ws = wb["2차중복후보"]
fills = [PatternFill("solid", fgColor="FFF3E0"), PatternFill("solid", fgColor="E3F2FD")]
cl_col = final_cols.index('N_CLUSTER') + 1
last_cl = None; band = -1
for r in range(2, ws.max_row+1):
    v = ws.cell(row=r, column=cl_col).value
    if not v: continue
    if v != last_cl:
        band = (band+1) % 2; last_cl = v
    for c in range(1, len(final_cols)+1):
        ws.cell(row=r, column=c).fill = fills[band]
for c in range(1, len(final_cols)+1):
    ws.cell(row=1, column=c).font = Font(bold=True)
ws.freeze_panes = "A2"
wb.save(out_path)

print(f"\n저장: {out_path}")
print(f"  2차중복후보 시트: {main.shape[0]}행 x {main.shape[1]}열")
print(f"  요약 시트: 신규 클러스터 {len(summ_df)}개")
