"""산업연관분석 계산 모듈 (브라우저의 Pyodide에서 실행).

기본부문·소분류·중분류·대분류 엑셀이 모두 같은 시트 구성(한국은행 투입산출표 형식)이므로
하나의 코드로 네 가지 분류를 처리한다. 모든 계수는 거래표(백만원)에서 직접 다시 계산하고,
엑셀에 들어 있는 생산·수입·부가가치 유발계수표와 비교해 검증한다.

단위 규칙
  거래액·유발액 : 백만원
  투입계수·유발계수·영향력/감응도계수 : 무단위(배)
  비율 : %   ·   가격 파급효과 : % (상승률)
"""
import json, io
import numpy as np
import openpyxl

FD_CODES = ['9111', '9112', '9121', '9122', '9131', '9132', '9140']
FD_NAMES = ['민간소비지출', '정부소비지출', '민간고정자본형성', '정부고정자본형성', '재고증감', '귀중품순취득', '수출']
SHEET_T, SHEET_D, SHEET_M = 'A표_총거래표(생산자)', 'A표_국산거래표(생산자)', 'A표_수입거래표(생산자)'

S = {}       # 현재 선택된 분류의 상태
STATES = {}  # 불러온 분류별 상태 (분류 간 비교에 사용)


def emit(x):
    return json.dumps(x, ensure_ascii=False, allow_nan=False)


def num(v):
    return float(v) if isinstance(v, (int, float)) else 0.0


def table(rows):
    """시트를 {행코드: {열코드: 값}} 형태로 바꾼다. 5행=열 코드, 7행부터 자료."""
    hdr = [str(c).strip() if c is not None else None for c in rows[4]]
    out = {}
    for r in rows[6:]:
        if not r or r[0] is None:
            continue
        out[str(r[0]).strip()] = {h: num(v) for h, v in zip(hdr, r) if h}
    return out


def initialize(raw, label):
    global S
    S = {}
    STATES[label] = S
    wb = openpyxl.load_workbook(io.BytesIO(bytes(raw)), read_only=True, data_only=True)
    book = {s: [tuple(r) for r in wb[s].values] for s in wb.sheetnames}
    wb.close()
    for need in (SHEET_T, SHEET_D, SHEET_M):
        if need not in book:
            raise ValueError(f"'{need}' 시트가 없습니다. 한국은행 투입산출표 형식의 엑셀인지 확인하세요.")
    rows = book[SHEET_T]
    codes = [str(c).strip() for c in rows[4][2:]
             if c is not None and str(c).strip().isdigit() and int(str(c)) < 9000]
    if len(codes) < 2 or len(set(codes)) != len(codes):
        raise ValueError('산업 코드를 읽지 못했습니다(5행에 열 코드가 있어야 함).')
    rname = {str(r[0]).strip(): str(r[1]).strip() for r in rows[6:] if r and r[0] is not None}
    names = [rname.get(c, c) for c in codes]
    T, D, M = table(book[SHEET_T]), table(book[SHEET_D]), table(book[SHEET_M])
    n = len(codes)
    g = lambda tab, i, j: tab.get(i, {}).get(j, 0.0)
    X = np.array([g(T, '9790', c) or g(T, c, '9310') for c in codes])
    Xs = np.where(X == 0, 1.0, X)
    Zd = np.array([[g(D, i, j) for j in codes] for i in codes])
    Zm = np.array([[g(M, i, j) for j in codes] for i in codes])
    Ad, Am = Zd / Xs, Zm / Xs
    L = np.linalg.inv(np.eye(n) - Ad)
    va = {k: np.array([g(T, k, c) for c in codes]) for k in ['9610', '9621', '9622', '9630', '9690']}
    v = va['9690'] / Xs
    Fd = np.array([[g(D, i, f) for f in FD_CODES] for i in codes])
    Ftot = np.array([[g(T, i, f) for f in FD_CODES] for i in codes])
    fm_direct = np.array([sum(g(M, i, f) for i in codes) for f in FD_CODES])
    S.update(book=book, codes=codes, names=names, idx={c: k for k, c in enumerate(codes)},
             X=X, Xs=Xs, Ad=Ad, Am=Am, L=L, M=Am @ L, V=v[:, None] * L, v=v, va=va,
             Fd=Fd, Ftot=Ftot, fm_direct=fm_direct, T=T, D=D, Mt=M, label=label)

    # 검증 1: (I-Ad)L = I   검증 2: 엑셀의 유발계수표와 재계산 값 비교
    res = {'역행렬 (I-Ad)·L = I': float(np.abs((np.eye(n) - Ad) @ L - np.eye(n)).max())}
    for sheet, key in [('생산유발계수', 'L'), ('수입유발계수', 'M'), ('부가가치유발계수', 'V')]:
        if sheet in book:
            t = table(book[sheet])
            try:
                ref = np.array([[t[i][j] for j in codes] for i in codes])
                res[f'{sheet} 시트와 재계산 차이'] = float(np.abs(ref - S[key]).max())
            except KeyError:
                res[f'{sheet} 시트와 재계산 차이'] = None
    ok = all(r is None or r < 1e-6 for r in res.values())
    total = {'총산출': float(X.sum()), '부가가치': float(va['9690'].sum()),
             '수입': float(sum(g(T, c, '9321') for c in codes)),
             '수출': float(sum(g(T, c, '9140') for c in codes))}
    S['info'] = {'label': label, 'n': n, 'sectors': [{'code': c, 'name': m} for c, m in zip(codes, names)],
                 'sheets': list(book), 'residuals': res, 'valid': ok, 'total': total}
    return emit(S['info'])


def info():
    """현재 선택된 분류의 기본 정보 (분류 전환 시 사용)."""
    return emit(S['info'])


def unit_of(rows):
    for r in rows[:5]:
        if r and r[0] and '단위' in str(r[0]):
            return str(r[0]).replace('단위 :', '').replace('단위:', '').strip()
    return '계수(무단위)'


def explore(sheet, rowcode):
    rows = S['book'][sheet]
    choices = [{'code': str(r[0]).strip(), 'name': str(r[1]).strip()} for r in rows[6:]
               if r and len(r) > 1 and r[0] is not None and r[1] is not None]
    chosen = next((r for r in rows[6:] if r and r[0] is not None and str(r[0]).strip() == rowcode), None)
    if chosen is None:
        chosen = next(r for r in rows[6:] if r and r[0] is not None and r[1] is not None)
    cells = []
    for i in range(2, len(rows[4])):
        if rows[4][i] is None:
            continue
        val = chosen[i] if i < len(chosen) else None
        if isinstance(val, (float, int)):
            val = float(val)
        elif val is not None:
            val = str(val)
        cells.append({'code': str(rows[4][i]).strip(), 'name': str(rows[5][i] or '').replace('\n', ' '), 'value': val})
    u = unit_of(rows)
    rc = str(chosen[0]).strip()
    if rc == '9812':
        u = '%'
    elif rc == '9811':
        u = '계수(무단위)'
    elif '계수' in str(rows[0][0] or sheet) and '백만원' not in u:
        u = '계수(무단위)'
    return emit({'rows': choices, 'selected': str(chosen[0]).strip(), 'name': str(chosen[1]).strip(),
                 'unit': u, 'title': str(rows[0][0] or sheet), 'cells': cells})


def structure():
    """산업별 기본 구조 지표 (총산출, 부가가치율, 수입의존도, 수출비중 등)."""
    c, T, Mt = S['codes'], S['T'], S['Mt']
    g = lambda tab, i, j: tab.get(i, {}).get(j, 0.0)
    out = []
    Xtot = S['X'].sum()
    for k, code in enumerate(c):
        X = S['X'][k]; Xs = S['Xs'][k]
        inter = g(T, '9590', code)
        imp_in = g(Mt, '9590', code)
        exp_ = g(T, code, '9140')
        supply = g(T, code, '9390') or (X + g(T, code, '9329'))
        out.append({'code': code, 'name': S['names'][k], 'output': X,
                    'share': X / Xtot * 100,
                    'valueAdded': float(S['va']['9690'][k]),
                    'vaRate': float(S['va']['9690'][k] / Xs * 100),
                    'wageRate': float(S['va']['9610'][k] / Xs * 100),
                    'interRate': inter / Xs * 100,
                    'importInputRate': imp_in / Xs * 100,
                    'exportRate': exp_ / Xs * 100,
                    'importShare': g(T, code, '9329') / supply * 100 if supply else 0.0})
    return emit({'rows': out})


VA_PARTS = [('9610', '피용자보수(노동소득)'), ('9621', '영업잉여(자본소득)'), ('9622', '고정자본소모'), ('9630', '생산세(보조금 공제)')]


def _sim(f, direct_imports=0.0, label=''):
    """국산품 최종수요 변화 f(백만원) → 생산·수입·부가가치 유발과 효과 분해, 소득 구성, GDP 영향."""
    x = S['L'] @ f
    m = S['M'] @ f
    v = S['V'] @ f
    direct = S['Ad'] @ f
    indirect = x - f - direct
    rows = [{'code': c, 'name': n, 'initial': float(f[k]), 'direct': float(direct[k]), 'indirect': float(indirect[k]),
             'production': float(x[k]), 'imports': float(m[k]), 'valueAdded': float(v[k])}
            for k, (c, n) in enumerate(zip(S['codes'], S['names']))]
    rows.sort(key=lambda r: abs(r['production']), reverse=True)
    F = float(f.sum() + direct_imports)
    imp = float(m.sum() + direct_imports)
    parts = [{'name': nm, 'value': float((S['va'][code] / S['Xs'] * x).sum())} for code, nm in VA_PARTS]
    total_va = float(S['va']['9690'].sum())
    return {'label': label, 'demand': F, 'domesticDemand': float(f.sum()), 'directImports': float(direct_imports),
            'production': float(x.sum()), 'imports': imp, 'valueAdded': float(v.sum()),
            'multiplier': float(x.sum() / F) if F else 0.0, 'vaMultiplier': float(v.sum() / F) if F else 0.0,
            'gdpShare': float(v.sum() / total_va * 100), 'vaParts': parts,
            'split': {'initial': float(f.sum()), 'direct': float(direct.sum()), 'indirect': float(indirect.sum())},
            'rows': rows}


def simulate(payload):
    """산업별 최종수요 충격. 단위는 입력과 같은 백만원."""
    shocks = json.loads(payload)
    f = np.zeros(len(S['codes']))
    for s in shocks:
        a = float(s['amount'])
        if not np.isfinite(a):
            raise ValueError('금액은 숫자여야 합니다.')
        f[S['idx'][s['code']]] += a
    if not np.abs(f).sum() > 0:
        raise ValueError('한 산업 이상에 0이 아닌 금액을 입력하세요.')
    return emit(_sim(f))


def item_shock(payload):
    """거시 시나리오: 최종수요 항목(소비·투자·수출 등)이 p% 변할 때. 산업 구성비는 2023년과 같다고 가정."""
    p = json.loads(payload)
    items = p['items'] if 'items' in p else [p]
    f = np.zeros(len(S['codes'])); dm = 0.0; labels = []
    for it in items:
        k = FD_CODES.index(it['code']); r = float(it['pct']) / 100
        if not np.isfinite(r) or r == 0:
            raise ValueError('변화율은 0이 아닌 숫자여야 합니다.')
        f += S['Fd'][:, k] * r
        dm += S['fm_direct'][k] * r
        labels.append(f"{FD_NAMES[k]} {it['pct']:+g}%")
    return emit(_sim(f, dm, ', '.join(labels)))


def ranking(payload):
    """정책 효율 순위: 각 산업에 같은 금액(백만원)을 쓸 때의 유발 효과. 계수는 열합(무단위)."""
    amount = float(json.loads(payload).get('amount', 1e6))
    L = S['L']
    wage = (S['va']['9610'] / S['Xs'])[:, None] * L
    rows = [{'code': c, 'name': n,
             'production': float(L[:, k].sum() * amount), 'valueAdded': float(S['V'][:, k].sum() * amount),
             'wages': float(wage[:, k].sum() * amount), 'imports': float(S['M'][:, k].sum() * amount),
             'prodMult': float(L[:, k].sum()), 'vaMult': float(S['V'][:, k].sum()),
             'wageMult': float(wage[:, k].sum()), 'impMult': float(S['M'][:, k].sum()),
             'spill': float((L[:, k].sum() - L[k, k]) / L[:, k].sum() * 100)}
            for k, (c, n) in enumerate(zip(S['codes'], S['names']))]
    return emit({'rows': rows, 'amount': amount})


def supply_risk(payload):
    """공급망 리스크: 산업별 수입 의존 구조, 특정 수입품에 대한 직·간접 의존도와 가격 노출도."""
    p = json.loads(payload)
    Am, M, L = S['Am'], S['M'], S['L']
    names, codes = S['names'], S['codes']
    out = {'overview': []}
    for j, (c, n) in enumerate(zip(codes, names)):
        top = np.argsort(-Am[:, j])[:3]
        tot = Am[:, j].sum()
        out['overview'].append({'code': c, 'name': n, 'directImport': float(tot * 100), 'totalImport': float(M[:, j].sum() * 100),
                                'top': ', '.join(f"{names[i]}({Am[i, j] / tot * 100:.0f}%)" for i in top if Am[i, j] > 0) if tot > 0 else '-',
                                'topShare': float(Am[top[0], j] / tot * 100) if tot > 0 else 0.0})
    # 수입품별 경제 전체 의존: 총수입유발(최종수요 기준) 상위 품목
    imp_total = M @ S['Fd'].sum(axis=1)
    order = np.argsort(-imp_total)
    out['products'] = [{'code': codes[i], 'name': names[i], 'induced': float(imp_total[i]),
                        'share': float(imp_total[i] / imp_total.sum() * 100)} for i in order[:15] if imp_total[i] > 0]
    if p.get('code'):
        i = S['idx'][p['code']]
        rate = float(p.get('rate', 10)) / 100
        dp = L.T @ (Am[i, :] * rate)
        out['target'] = {'code': codes[i], 'name': names[i], 'rate': rate * 100}
        out['exposure'] = sorted([{'code': c, 'name': n, 'direct': float(Am[i, j] * 100), 'total': float(M[i, j] * 100),
                                   'price': float(dp[j] * 100)} for j, (c, n) in enumerate(zip(codes, names))],
                                 key=lambda r: -r['total'])
    return emit(out)


def linkages():
    """영향력계수(후방연관)·감응도계수(전방연관)와 산업 유형."""
    L = S['L']
    col, row = L.sum(axis=0), L.sum(axis=1)
    bl, fl = col / col.mean(), row / row.mean()
    vm, mm = S['V'].sum(axis=0), S['M'].sum(axis=0)

    def kind(b, f):
        if b >= 1 and f >= 1: return '중간재형(핵심)'
        if b >= 1: return '최종수요형'
        if f >= 1: return '기반산업형'
        return '독립형'
    rows = [{'code': c, 'name': n, 'backward': float(bl[k]), 'forward': float(fl[k]), 'type': kind(bl[k], fl[k]),
             'prodMult': float(col[k]), 'vaMult': float(vm[k]), 'impMult': float(mm[k]), 'output': float(S['X'][k])}
            for k, (c, n) in enumerate(zip(S['codes'], S['names']))]
    return emit({'rows': rows})


def price(payload):
    """원가 상승의 가격 파급효과(레온티에프 가격모형, 비용 전가 100% 가정). 결과 단위 %."""
    p = json.loads(payload)
    r = float(p['rate']) / 100
    if not np.isfinite(r):
        raise ValueError('상승률은 숫자여야 합니다.')
    n = len(S['codes']); Xs = S['Xs']; Ad = S['Ad']
    mode = p['mode']
    fixed = None
    if mode == 'wage':
        dc = S['va']['9610'] / Xs * r
    elif mode == 'va':
        dc = S['v'] * r
    elif mode == 'import_all':
        dc = S['Am'].sum(axis=0) * r
    elif mode == 'import_one':
        dc = S['Am'][S['idx'][p['code']], :] * r
    elif mode == 'sector':
        fixed = S['idx'][p['code']]
    else:
        raise ValueError('알 수 없는 분석 유형')
    if fixed is None:
        dp = S['L'].T @ dc
    else:
        # 특정 산업 가격을 r만큼 외생적으로 올리고 나머지 산업의 파급을 계산
        o = [k for k in range(n) if k != fixed]
        Aoo = Ad[np.ix_(o, o)]
        push = Ad[fixed, o] * r
        dpo = np.linalg.solve(np.eye(len(o)) - Aoo.T, push)
        dp = np.zeros(n); dp[o] = dpo; dp[fixed] = r
    w = S['Ftot'][:, 0]  # 민간소비지출(국산+수입 포함 총거래표) 가중치
    avg_c = float((dp * w).sum() / w.sum() * 100) if w.sum() else 0.0
    avg_x = float((dp * S['X']).sum() / S['X'].sum() * 100)
    rows = [{'code': c, 'name': m, 'change': float(dp[k] * 100)} for k, (c, m) in enumerate(zip(S['codes'], S['names']))]
    rows.sort(key=lambda x: x['change'], reverse=True)
    return emit({'rows': rows, 'avgConsumption': avg_c, 'avgOutput': avg_x})


def demand_items():
    """최종수요 항목별 유발액·유발계수·의존도 (단위: 백만원, 계수는 무단위, 의존도 %)."""
    L, M, V = S['L'], S['M'], S['V']
    Fd, Ftot = S['Fd'], S['Ftot']
    xi, mi, vi = L @ Fd, M @ Fd + 0, V @ Fd
    items = []
    for k, (code, name) in enumerate(zip(FD_CODES, FD_NAMES)):
        tot = float(Ftot[:, k].sum())
        imp = float(mi[:, k].sum() + S['fm_direct'][k])
        items.append({'code': code, 'name': name, 'demand': tot, 'production': float(xi[:, k].sum()),
                      'valueAdded': float(vi[:, k].sum()), 'imports': imp,
                      'prodCoef': float(xi[:, k].sum() / tot) if tot else 0.0,
                      'vaCoef': float(vi[:, k].sum() / tot) if tot else 0.0,
                      'impCoef': imp / tot if tot else 0.0})
    xs = xi.sum(axis=1); xs_safe = np.where(xs == 0, 1, xs)
    dep = [{'code': c, 'name': n, **{FD_NAMES[k]: float(xi[i, k] / xs_safe[i] * 100) for k in range(len(FD_CODES))}}
           for i, (c, n) in enumerate(zip(S['codes'], S['names']))]
    return emit({'items': items, 'dependency': dep, 'itemNames': FD_NAMES})


def use(label):
    """이미 불러온 분류로 전환한다."""
    global S
    if label not in STATES:
        raise ValueError(label + ' 자료를 먼저 불러오세요.')
    S = STATES[label]
    return emit({'label': label, 'n': len(S['codes'])})


def loaded():
    return emit(list(STATES))


def compare(payload):
    """같은 산업을 분류 수준별로 비교: 생산·부가가치·수입 유발계수(열합)와 영향력·감응도계수."""
    want = json.loads(payload)  # {label: code}
    out = []
    for label, code in want.items():
        st = STATES.get(label)
        if st is None or code not in st['idx']:
            continue
        k = st['idx'][code]
        L = st['L']
        col, row = L.sum(axis=0), L.sum(axis=1)
        out.append({'label': label, 'code': code, 'name': st['names'][k], 'n': len(st['codes']),
                    'prodMult': float(col[k]), 'vaMult': float(st['V'][:, k].sum()), 'impMult': float(st['M'][:, k].sum()),
                    'backward': float(col[k] / col.mean()), 'forward': float(row[k] / row.mean()),
                    'output': float(st['X'][k])})
    return emit({'rows': out})
