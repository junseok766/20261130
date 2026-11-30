"""산업연관분석 모델 (브라우저의 Pyodide 와 일반 CPython 양쪽에서 동작).

한국은행 2023년 산업연관표(연장표) 투입산출표(생산자가격)를 읽어
  - 시트/산업 목록, 투입·산출 구조 지표
  - 레온티에프 역행렬 기반 생산·부가가치·수입·취업 유발효과
  - 영향력계수/감응도계수 (핵심 산업 분류)
  - 수요충격 시나리오, 가격(비용) 파급, 최종수요 항목별 효과
  - 분류 수준(대·중·소·기본부문) 간 비교
를 계산한다. 모든 공개 함수는 JSON 직렬화 가능한 값을 반환한다.

단위: 거래표 금액 = 백만원 / 계수 = 무차원(원/원) / 취업계수 = 명/10억원 / 시나리오 입력 = 억원
"""
import json
import re

import numpy as np
import openpyxl

LEVELS = {'large': '대분류', 'mid': '중분류', 'small': '소분류', 'basic': '기본부문'}
FD_ITEMS = ['9111', '9112', '9121', '9122', '9131', '9132', '9140']
FD_NAMES = {'9111': '민간소비지출', '9112': '정부소비지출', '9121': '민간고정자본형성', '9122': '정부고정자본형성',
            '9131': '재고증감', '9132': '귀중품순취득', '9140': '수출'}
FD_GROUPS = [('민간소비', ['9111']), ('정부소비', ['9112']), ('투자', ['9121', '9122', '9131', '9132']), ('수출', ['9140'])]
SHEET_INFO = {
    'A표_총거래표(생산자)': ('국산품+수입품을 합한 산업 간 거래·최종수요·부가가치 (기준 표)', '백만원'),
    'A표_수입거래표(생산자)': ('수입품만의 거래표', '백만원'),
    'A표_국산거래표(생산자)': ('국산품만의 거래표 (총거래표 − 수입거래표)', '백만원'),
    '총투입계수(A)': ('중간투입액 ÷ 총투입(총산출). 열(구입 산업)별 투입 구조', '원/원 (무차원)'),
    '수입투입계수(Am)': ('수입 중간재 투입액 ÷ 총투입', '원/원 (무차원)'),
    '국산투입계수(Ad)': ('국산 중간재 투입액 ÷ 총투입', '원/원 (무차원)'),
    '생산유발계수': ('국산품 최종수요 1단위가 각 산업의 생산을 유발하는 크기 (레온티에프 역행렬)', '원/원 (무차원)'),
    '수입유발계수': ('최종수요 1단위가 유발하는 수입 중간재 규모 (열합 = 산업별 수입유발계수)', '원/원 (무차원)'),
    '부가가치유발계수': ('최종수요 1단위가 유발하는 부가가치 (열합 = 산업별 부가가치유발계수)', '원/원 (무차원)'),
    '최종수요 항목별 생산유발액': ('소비·투자·수출 등 최종수요 항목별 생산유발액', '백만원'),
    '최종수요 항목별 수입유발액': ('최종수요 항목별 수입유발액', '백만원'),
    '최종수요 항목별 부가가치유발액': ('최종수요 항목별 부가가치유발액', '백만원'),
}

DB = {}      # level -> 계산 결과
CLS = {}     # 상품분류
EMP = {}     # 대분류 취업계수/고용계수(2023)


def _log(msg):
    try:
        import js  # Pyodide 에서만 존재
        js.pyProgress(msg)
    except Exception:
        pass


def _norm(s):
    s = str(s or '').replace('\xa0', '')
    s = re.sub(r'(?<=[^\d])\d\)$', '', s.strip())
    return re.sub(r'[\s,·․‧・ㆍ　]|및', '', s)


def _clean(s):
    return re.sub(r'\s+', ' ', str(s or '').replace('　', ' ').replace('\n', ' ')).strip()


# --------------------------------------------------------------------------- 보조 자료
def load_classification(path):
    """상품분류.xlsx -> 기본부문/소/중/대분류 계층"""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    rows = list(wb.worksheets[0].iter_rows(min_row=4, values_only=True))
    st = lambda v: str(v).strip() if v not in (None, '') else None
    cb = cs = cm = cl = None
    names = {'basic': {}, 'small': {}, 'mid': {}, 'large': {}}
    h = {'basic': {}, 'small': {}, 'mid': {}, 'large': {}}
    for r in rows:
        if st(r[2]): cs = st(r[2])
        if st(r[4]): cm = st(r[4])
        if st(r[6]): cl = st(r[6])
        if st(r[0]): cb = st(r[0])
        for lv, code, nm in (('basic', st(r[0]), r[1]), ('small', st(r[2]), r[3]), ('mid', st(r[4]), r[5]), ('large', st(r[6]), r[7])):
            if code and nm: names[lv][code] = _clean(nm)
        if cb and st(r[0]): h['basic'][cb] = (cs, cm, cl)
        if cs: h['small'][cs] = (cs, cm, cl)
        if cm: h['mid'][cm] = (None, cm, cl)
        if cl: h['large'][cl] = (None, None, cl)
    CLS.clear(); CLS.update(names=names, h=h)
    return {'basic': len(h['basic']), 'small': len(h['small']), 'mid': len(h['mid']), 'large': len(h['large'])}


def load_employment(path):
    """요약 엑셀 18번 시트(대분류 취업계수·고용계수, 2023) -> {대분류코드: (취업계수, 고용계수)}"""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    n2c = {_norm(n): c for c, n in CLS['names']['large'].items()}
    n2c[_norm('제조임가공·산업용 장비 수리')] = 'C14'
    out = {}
    for r in wb['18. 취업계수 및 고용계수'].iter_rows(min_row=6, values_only=True):
        label = next((c for c in r if isinstance(c, str) and c.strip(' \xa0')), None)
        nums = [c for c in r if isinstance(c, (int, float))]
        if label is None or len(nums) < 8: continue
        code = n2c.get(_norm(label))
        if code and code not in out: out[code] = (float(nums[3]), float(nums[7]))
    EMP.clear(); EMP.update(out)
    return {'sectors': len(out)}


def inspect_workbook(path):
    """엑셀의 시트 목록과 크기, 설명, 단위"""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    res = []
    for ws in wb.worksheets:
        info = SHEET_INFO.get(ws.title, ('', ''))
        res.append({'sheet': ws.title, 'rows': ws.max_row, 'cols': ws.max_column, 'desc': info[0], 'unit': info[1]})
    return res


# --------------------------------------------------------------------------- 엑셀 읽기
def _read_sheet(wb, name):
    """-> (col_index{code:i}, names_by_col{code:name}, rows{code:row_tuple})"""
    ws = wb[name]
    cidx, cname, rows = {}, {}, {}
    for i, r in enumerate(ws.iter_rows(values_only=True), start=1):
        if i == 5:
            for k, h in enumerate(r):
                if h is not None and k >= 2: cidx[str(h).strip()] = k
        elif i == 6:
            for k, h in enumerate(r):
                if h is not None and k >= 2: cname[k] = _clean(h)
        elif i >= 7 and r[0] is not None:
            rows[str(r[0]).strip()] = r
    return cidx, cname, rows


def _block(rows, rcodes, cidx, ccodes):
    return np.array([[(rows[i][cidx[j]] or 0) if i in rows else 0 for j in ccodes] for i in rcodes], dtype=float)


def load_io(level, path, validate=True):
    """투입산출표를 읽고 모든 계수를 계산해 DB 에 저장한다."""
    _log(f'{LEVELS[level]} 투입산출표 읽는 중…')
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    sheets = [ws.title for ws in wb.worksheets]
    cidx, cname, tot = _read_sheet(wb, 'A표_총거래표(생산자)')
    codes = []
    for h, i in cidx.items():
        if h == '9090': break
        codes.append(h)
    n = len(codes)
    names = [cname[cidx[c]] for c in codes]
    Z = _block(tot, codes, cidx, codes)
    x = np.array([tot['9790'][cidx[c]] or 0 for c in codes], float)
    va = np.array([tot['9690'][cidx[c]] or 0 for c in codes], float)
    inter = np.array([tot['9590'][cidx[c]] or 0 for c in codes], float)
    va_parts = {k: np.array([(tot[k][cidx[c]] or 0) if k in tot else 0 for c in codes], float)
                for k in ('9610', '9621', '9622', '9630')}
    FDt = _block(tot, codes, cidx, FD_ITEMS)
    sup = {k: np.array([tot[c][cidx[k]] or 0 for c in codes], float) for k in ('9321', '9390', '9290', '9090', '9140')}
    _log('수입·국산 거래표 읽는 중…')
    ci2, _, imp = _read_sheet(wb, 'A표_수입거래표(생산자)')
    _, _, dom = _read_sheet(wb, 'A표_국산거래표(생산자)')
    M = _block(imp, codes, ci2, codes)
    D = _block(dom, codes, ci2, codes)
    FDm = _block(imp, codes, ci2, FD_ITEMS)
    FDd = _block(dom, codes, ci2, FD_ITEMS)
    _log('유발계수 계산 중…')
    inv = np.where(x > 0, 1.0 / np.where(x > 0, x, 1), 0.0)
    A, Am, Ad = Z * inv, M * inv, D * inv
    L = np.linalg.inv(np.eye(n) - Ad)
    v = va * inv                      # 부가가치율
    m = M.sum(0) * inv                # 수입(중간재) 의존도
    colL, rowL = L.sum(0), L.sum(1)
    vam, impm = v @ L, m @ L
    infl, sens = colL / colL.mean(), rowL / rowL.mean()
    # 계층·취업계수
    hier = []
    for c in codes:
        s, md, lg = CLS['h'][level].get(c, (None, None, None)) if CLS else (None, None, None)
        hier.append((s, md, lg))
    large = [h[2] if h[2] else (c if level == 'large' else None) for h, c in zip(hier, codes)]
    e = np.array([EMP.get(l, (0.0, 0.0))[0] for l in large], float)
    w = np.array([EMP.get(l, (0.0, 0.0))[1] for l in large], float)
    # 최종수요 항목별 유발
    groups = []
    for gname, items in FD_GROUPS:
        idx = [FD_ITEMS.index(k) for k in items]
        y = FDd[:, idx].sum(1)
        groups.append((gname, y, L @ y, FDm[:, idx].sum()))
    bal = float(np.abs(L @ FDd.sum(1) - x).max() / max(x.max(), 1))
    DB[level] = dict(codes=codes, names=names, idx={c: i for i, c in enumerate(codes)}, Z=Z, D=D, M=M, A=A, Am=Am, Ad=Ad, L=L,
                     x=x, va=va, inter=inter, vp=va_parts, FDt=FDt, FDd=FDd, FDm=FDm, sup=sup, v=v, m=m, vam=vam, impm=impm,
                     colL=colL, rowL=rowL, infl=infl, sens=sens, hier=hier, large=large, e=e, w=w, groups=groups)
    res = {'level': level, 'label': LEVELS[level], 'n': n, 'sheets': sheets,
           'totalOutput': float(x.sum()), 'balanceError': bal, 'checks': []}
    if validate:
        _log('공식 시트와 대조 검증 중…')
        res['checks'] = _validate(wb, level, codes, cidx, L, vam, impm)
    _log('완료')
    return res


def _validate(wb, level, codes, cidx, L, vam, impm):
    out = []
    try:
        ci, _, lr = _read_sheet(wb, '생산유발계수')
        Ls = _block(lr, codes, ci, codes)
        out.append({'name': '생산유발계수 행렬', 'maxDiff': float(np.abs(L - Ls).max())})
        for sh, calc, nm in (('부가가치유발계수', vam, '부가가치유발계수(열합)'), ('수입유발계수', impm, '수입유발계수(열합)')):
            ci, _, rr = _read_sheet(wb, sh)
            row = rr.get('9590') or rr.get('9519')
            sv = np.array([row[ci[c]] for c in codes], float)
            out.append({'name': nm, 'maxDiff': float(np.abs(calc - sv).max())})
    except Exception as ex:  # 시트 구조가 다르면 검증만 생략
        out.append({'name': '검증 생략', 'maxDiff': None, 'note': str(ex)})
    return out


# --------------------------------------------------------------------------- 조회
def _r(a, k=4):
    return np.round(np.nan_to_num(np.asarray(a, float)), k).tolist()


def sector_table(level):
    """산업별 구조·파급 지표 전체 표"""
    d = DB[level]; x = d['x']; inv = np.where(x > 0, 1 / np.where(x > 0, x, 1), 0)
    N = CLS['names'] if CLS else {}
    rows = []
    sup = d['sup']
    tot_fd_out = sum(g[2] for g in d['groups'])
    for j, c in enumerate(d['codes']):
        s, md, lg = d['hier'][j]
        gsh = [float(g[2][j] / x[j]) if x[j] else 0 for g in d['groups']]
        rows.append({
            'code': c, 'name': d['names'][j],
            'large': N.get('large', {}).get(lg, '') if lg else (d['names'][j] if level == 'large' else ''),
            'mid': N.get('mid', {}).get(md, '') if md else '', 'small': N.get('small', {}).get(s, '') if s else '',
            'output': float(x[j]), 'va': float(d['va'][j]), 'vaRate': float(d['v'][j]),
            'interRate': float(d['inter'][j] * inv[j]), 'impDep': float(d['m'][j]),
            'domShare': float(d['Ad'][:, j].sum()), 'exportRate': float(sup['9140'][j] * inv[j]),
            'importRate': float(sup['9321'][j] / sup['9390'][j]) if sup['9390'][j] else 0.0,
            'prodMult': float(d['colL'][j]), 'vaMult': float(d['vam'][j]), 'impMult': float(d['impm'][j]),
            'infl': float(d['infl'][j]), 'sens': float(d['sens'][j]),
            'empCoef': float(d['e'][j]), 'wageCoef': float(d['w'][j]),
            'empMult': float(d['e'] @ d['L'][:, j]), 'wageMult': float(d['w'] @ d['L'][:, j]),
            'fdShare': gsh,
        })
    return {'level': level, 'rows': rows, 'fdGroups': [g[0] for g in d['groups']], 'employmentEstimated': level != 'large'}


def sector_detail(level, code, topn=10):
    d = DB[level]; j = d['idx'][code]; x = d['x'][j]
    Z, names = d['Z'], d['names']
    inv = 1 / x if x else 0
    # 후방(투입) 구조
    buy = Z[:, j]; order = np.argsort(-buy)[:topn]
    suppliers = [{'code': d['codes'][i], 'name': names[i], 'amount': float(buy[i]), 'share': float(buy[i] * inv)} for i in order if buy[i] > 0]
    # 전방(판매) 구조
    sell = Z[j, :]; inter_sales = sell.sum()
    order = np.argsort(-sell)[:topn]
    buyers = [{'code': d['codes'][i], 'name': names[i], 'amount': float(sell[i]), 'share': float(sell[i] / inter_sales) if inter_sales else 0} for i in order if sell[i] > 0]
    vp = d['vp']
    cost = [('국산 중간투입', float(d['D'][:, j].sum())), ('수입 중간투입', float(d['M'][:, j].sum())),
            ('피용자보수', float(vp['9610'][j])), ('영업잉여', float(vp['9621'][j])),
            ('고정자본소모', float(vp['9622'][j])), ('생산세(보조금공제)', float(vp['9630'][j]))]
    fd = [(FD_NAMES[k], float(d['FDt'][j, i])) for i, k in enumerate(FD_ITEMS)]
    # 유발효과 분포: 이 산업 최종수요 1단위가 다른 산업에 미치는 생산
    col = d['L'][:, j]; order = np.argsort(-col)[:topn + 1]
    spill = [{'code': d['codes'][i], 'name': names[i], 'coef': float(col[i])} for i in order]
    return {'code': code, 'name': names[j], 'output': float(x), 'cost': cost, 'finalDemand': fd,
            'intermediateSales': float(inter_sales), 'suppliers': suppliers, 'buyers': buyers, 'spill': spill}


def matrix_view(level, kind, rq='', cq='', nmax=25):
    d = DB[level]
    mats = {'Z': ('총거래표', d['Z'], '백만원'), 'D': ('국산거래표', d['D'], '백만원'), 'M': ('수입거래표', d['M'], '백만원'),
            'A': ('총투입계수(A)', d['A'], '원/원'), 'Ad': ('국산투입계수(Ad)', d['Ad'], '원/원'),
            'Am': ('수입투입계수(Am)', d['Am'], '원/원'), 'L': ('생산유발계수(L)', d['L'], '원/원')}
    title, M, unit = mats[kind]

    def pick(q):
        toks = [t.strip().lower() for t in re.split(r'[,;]', q) if t.strip()]
        if not toks:
            return list(np.argsort(-d['x'])[:nmax]), None
        hit = [i for i, (c, nm) in enumerate(zip(d['codes'], d['names'])) if any(t == c.lower() or t in nm.lower() for t in toks)]
        return hit[:nmax], len(hit)
    ri, rn = pick(rq); ci, cn = pick(cq)
    return {'title': title, 'unit': unit, 'rows': [[d['codes'][i], d['names'][i]] for i in ri],
            'cols': [[d['codes'][i], d['names'][i]] for i in ci],
            'data': [[float(M[i, j]) for j in ci] for i in ri], 'rowMatches': rn, 'colMatches': cn, 'limit': nmax}


# --------------------------------------------------------------------------- 시나리오
def simulate(level, shocks):
    """shocks: [{code, amount}]  amount 단위=억원 (국산품 최종수요 증가). 음수도 가능."""
    d = DB[level]; n = len(d['codes'])
    dF = np.zeros(n)
    for s in shocks:
        dF[d['idx'][s['code']]] += float(s['amount']) * 100.0         # 억원 -> 백만원
    dX = d['L'] @ dF
    dVA, dIM = d['v'] * dX, d['m'] * dX
    jobs, wage = d['e'] * dX / 1000.0, d['w'] * dX / 1000.0            # 명/10억원 × 백만원 ÷ 1000
    tot = float(dF.sum()) or 1.0
    order = np.argsort(-np.abs(dX))[:25]
    rows = [{'code': d['codes'][i], 'name': d['names'][i], 'direct': float(dF[i] / 100), 'output': float(dX[i] / 100),
             'va': float(dVA[i] / 100), 'imp': float(dIM[i] / 100), 'jobs': float(jobs[i]), 'wage': float(wage[i])}
            for i in order if abs(dX[i]) > 0]
    groups = {}
    for i in range(n):
        lg = d['large'][i] or '기타'
        g = groups.setdefault(lg, {'name': CLS['names']['large'].get(lg, lg) if CLS else lg, 'output': 0.0, 'jobs': 0.0, 'va': 0.0})
        g['output'] += dX[i] / 100; g['jobs'] += jobs[i]; g['va'] += dVA[i] / 100
    return {'demand': float(dF.sum() / 100), 'output': float(dX.sum() / 100), 'va': float(dVA.sum() / 100),
            'imp': float(dIM.sum() / 100), 'jobs': float(jobs.sum()), 'wage': float(wage.sum()),
            'mult': {'output': float(dX.sum() / tot), 'va': float(dVA.sum() / tot), 'imp': float(dIM.sum() / tot),
                     'jobsPer10bn': float(jobs.sum() / (tot / 1000.0))},
            'rows': rows, 'groups': sorted(groups.values(), key=lambda g: -abs(g['output']))[:15],
            'employmentEstimated': level != 'large'}


def price_shock(level, code, pct):
    """비용(가격) 파급: 한 산업 제품가격이 pct % 오를 때 국산 투입계수를 통한 다른 산업 가격 상승률(%)."""
    d = DB[level]; n = len(d['codes']); k = d['idx'][code]
    Ad = d['Ad']; rest = [i for i in range(n) if i != k]
    dp = np.zeros(n); dp[k] = float(pct)
    Brr = Ad[np.ix_(rest, rest)]
    rhs = Ad[k, rest] * float(pct)
    dp[rest] = np.linalg.solve(np.eye(n - 1) - Brr.T, rhs)
    w_c = d['FDd'][:, 0]; w_all = d['FDd'].sum(1)
    cons = float(dp @ w_c / w_c.sum()) if w_c.sum() else 0.0
    allp = float(dp @ w_all / w_all.sum()) if w_all.sum() else 0.0
    order = np.argsort(-dp)[:16]
    return {'name': d['names'][k], 'pct': float(pct), 'consumerAvg': cons, 'finalDemandAvg': allp,
            'rows': [{'code': d['codes'][i], 'name': d['names'][i], 'dp': float(dp[i])} for i in order]}


def fd_effects(level):
    """최종수요 항목(민간소비·정부소비·투자·수출)별 유발효과 합계."""
    d = DB[level]
    out = []
    for gname, y, X, imp_fd in d['groups']:
        out.append({'group': gname, 'demand': float(y.sum() / 100), 'output': float(X.sum() / 100),
                    'va': float((d['v'] * X).sum() / 100), 'impInter': float((d['m'] * X).sum() / 100),
                    'impFinal': float(imp_fd / 100), 'jobs': float((d['e'] * X).sum() / 1000),
                    'wage': float((d['w'] * X).sum() / 1000)})
    return {'rows': out, 'employmentEstimated': level != 'large'}


# --------------------------------------------------------------------------- 분류 수준 비교
def compare_levels():
    res = []
    for lv in ('large', 'mid', 'small', 'basic'):
        if lv not in DB: continue
        d = DB[lv]; x = d['x']; wx = x / x.sum()
        res.append({'level': lv, 'label': LEVELS[lv], 'n': len(x), 'output': float(x.sum()),
                    'prodMultW': float(wx @ d['colL']), 'vaMultW': float(wx @ d['vam']), 'impMultW': float(wx @ d['impm']),
                    'empMultW': float(wx @ np.array([d['e'] @ d['L'][:, j] for j in range(len(x))])),
                    'keyCount': int(((d['infl'] > 1) & (d['sens'] > 1)).sum()),
                    'maxProd': float(d['colL'].max())})
    return res


def drilldown(large_code):
    """대분류 하나에 속하는 하위 부문을 각 분류 수준에서 보여준다 (로드된 수준만)."""
    res = []
    for lv in ('large', 'mid', 'small', 'basic'):
        if lv not in DB: continue
        d = DB[lv]; N = CLS['names']
        idx = [i for i, l in enumerate(d['large']) if l == large_code]
        if not idx: continue
        x = d['x'][idx]; wx = x / x.sum() if x.sum() else x
        res.append({'level': lv, 'label': LEVELS[lv], 'n': len(idx), 'output': float(x.sum()),
                    'prodMultW': float(wx @ d['colL'][idx]), 'vaMultW': float(wx @ d['vam'][idx]),
                    'impMultW': float(wx @ d['impm'][idx]),
                    'rows': [{'code': d['codes'][i], 'name': d['names'][i], 'output': float(d['x'][i]), 'prodMult': float(d['colL'][i]),
                              'vaMult': float(d['vam'][i]), 'impMult': float(d['impm'][i]), 'infl': float(d['infl'][i]),
                              'sens': float(d['sens'][i])} for i in sorted(idx, key=lambda i: -d['x'][i])[:60]]})
    return res


def large_options():
    return [{'code': c, 'name': n} for c, n in CLS['names']['large'].items()]


# --------------------------------------------------------------------------- JS 진입점
def call_json(fn, args_json='[]'):
    args = json.loads(args_json)
    return json.dumps(globals()[fn](*args), ensure_ascii=False, allow_nan=False)
