"""기본부문(380) 투입산출표를 소분류(165)·중분류(83)·대분류(33)로 집계하는 스크립트.

사용법 (웹앱 실행에는 필요 없음, 자료를 다시 만들 때만 사용):
    python tools/build_levels.py data/io-2023-basic.xlsx data

방법
  1) 총거래표·국산거래표·수입거래표(금액, 백만원)의 행과 열을 분류표에 따라 합산한다.
  2) 합산된 거래표로 투입계수, 생산·수입·부가가치 유발계수, 최종수요 항목별 유발액을
     한국은행과 같은 정의로 다시 계산해 같은 시트 구성의 엑셀로 저장한다.
  3) 분류 연결: 소분류 = 기본부문 코드 앞 3자리, 중분류 = 앞 2자리,
     대분류 = 중분류를 아래 LARGE 표에 따라 묶음(한국은행 2020년 기준 33부문 체계).
"""
import sys, csv, json, os
import numpy as np
import openpyxl
from openpyxl.styles import Font

MID_NAMES = {
 '01':'작물','02':'축산물','03':'임산물','04':'수산물','05':'농림어업 서비스',
 '06':'석탄, 원유 및 천연가스','07':'금속 및 비금속광물','08':'식료품','09':'음료품','10':'담배',
 '11':'섬유 및 의복','12':'가죽제품','13':'목재 및 목제품','14':'펄프 및 종이제품','15':'인쇄 및 기록매체 복제',
 '16':'석탄 및 석유제품','17':'기초화학물질','18':'합성수지 및 합성고무','19':'화학섬유','20':'의약품',
 '21':'비료 및 농약','22':'기타 화학제품','23':'플라스틱제품','24':'고무제품','25':'유리제품',
 '26':'도자기, 시멘트 및 기타 비금속광물제품','27':'철강제품','28':'비철금속제품','29':'금속 주물','30':'금속가공제품',
 '31':'반도체','32':'전자표시장치','33':'기타 전자부품','34':'컴퓨터 및 주변기기','35':'통신·방송 및 영상·음향기기',
 '36':'정밀기기','37':'전기장비','38':'일반목적용 기계','39':'특수목적용 기계','40':'자동차',
 '41':'선박','42':'기타 운송장비','43':'기타 제조업 제품','44':'제조임가공 및 산업용 장비 수리','45':'전력',
 '46':'도시가스, 증기 및 온수','47':'수도','48':'하수, 폐수 및 분뇨처리','49':'폐기물 처리 및 자원재활용','50':'건물건설 및 건축보수',
 '51':'토목건설','52':'도소매 및 상품중개서비스','53':'육상운송서비스','54':'수상운송서비스','55':'항공운송서비스',
 '56':'운송보조서비스','57':'우편 및 소화물전문운송','58':'음식점 및 숙박서비스','59':'통신서비스','60':'방송서비스',
 '61':'정보서비스','62':'소프트웨어 및 기타 IT서비스','63':'출판서비스','64':'영상·오디오물 제작 및 배급','65':'금융서비스',
 '66':'보험 및 연금','67':'금융 및 보험 보조서비스','68':'주거서비스','69':'비주거 부동산서비스','70':'연구개발',
 '71':'법무·회계·경영지원 및 광고','72':'건축·공학 및 기타 과학기술서비스','73':'장비·용품 및 지식재산권 임대','74':'사업지원서비스','75':'공공행정, 국방 및 사회보장',
 '76':'교육서비스','77':'의료 및 보건','78':'사회복지서비스','79':'문화서비스','80':'스포츠 및 오락서비스',
 '81':'회원단체','82':'수리 및 기타 개인서비스','83':'기타'}

LARGE = [  # (대분류 코드, 이름, 포함 중분류 코드 범위)
 ('01','농림수산품',(1,5)),('02','광산품',(6,7)),('03','음식료품',(8,10)),('04','섬유 및 가죽제품',(11,12)),
 ('05','목재 및 종이, 인쇄',(13,15)),('06','석탄 및 석유제품',(16,16)),('07','화학제품',(17,24)),
 ('08','비금속광물제품',(25,26)),('09','1차 금속제품',(27,29)),('10','금속가공제품',(30,30)),
 ('11','컴퓨터, 전자 및 광학기기',(31,36)),('12','전기장비',(37,37)),('13','기계 및 장비',(38,39)),
 ('14','운송장비',(40,42)),('15','기타 제조업 제품',(43,43)),('16','제조임가공 및 산업용 장비 수리',(44,44)),
 ('17','전력, 가스 및 증기',(45,46)),('18','수도, 폐기물처리 및 재활용서비스',(47,49)),('19','건설',(50,51)),
 ('20','도소매 및 상품중개서비스',(52,52)),('21','운송서비스',(53,57)),('22','음식점 및 숙박서비스',(58,58)),
 ('23','정보통신 및 방송 서비스',(59,64)),('24','금융 및 보험 서비스',(65,67)),('25','부동산서비스',(68,69)),
 ('26','전문, 과학 및 기술 서비스',(70,72)),('27','사업지원서비스',(73,74)),('28','공공행정, 국방 및 사회보장',(75,75)),
 ('29','교육서비스',(76,76)),('30','보건 및 사회복지 서비스',(77,78)),('31','예술, 스포츠 및 여가 관련 서비스',(79,80)),
 ('32','기타 서비스',(81,82)),('33','기타',(83,83))]

FD = ['9111','9112','9121','9122','9131','9132','9140']
VA_ROWS = ['9610','9621','9622','9630']


def large_of(mid):
    m = int(mid)
    for code, name, (a, b) in LARGE:
        if a <= m <= b:
            return code, name
    raise KeyError(mid)


def read_table(wb, sheet):
    rows = list(wb[sheet].values)
    hdr = [str(c) if c is not None else None for c in rows[4]]
    names = {str(c): str(n) for c, n in zip(rows[4], rows[5]) if c is not None}
    data, rnames = {}, {}
    for r in rows[6:]:
        if not r or r[0] is None:
            continue
        k = str(r[0])
        rnames[k] = str(r[1])
        data[k] = {h: (float(v) if isinstance(v, (int, float)) else 0.0)
                   for h, v in zip(hdr, r) if h is not None and h[:1].isdigit()}
    return {'rows': data, 'colnames': names, 'rownames': rnames,
            'meta': [rows[0][0], rows[1][0], rows[2][0], rows[3][0]]}


def aggregate(tab, groups):
    """groups: list of (newcode, newname, [basic codes]). 비산업 행·열(9xxx)은 그대로 둔다."""
    sec_of = {b: g[0] for g in groups for b in g[2]}
    out = {}
    for rk, row in tab['rows'].items():
        nk = sec_of.get(rk, rk)
        dst = out.setdefault(nk, {})
        for ck, v in row.items():
            nc = sec_of.get(ck, ck)
            dst[nc] = dst.get(nc, 0.0) + v
    return out


class Level:
    def __init__(self, groups, T, D, M):
        self.codes = [g[0] for g in groups]
        self.names = [g[1] for g in groups]
        self.T, self.D, self.M = T, D, M
        c = self.codes
        n = len(c)
        self.X = np.array([T['9790'][k] for k in c])
        Z = np.array([[T[i].get(j, 0) for j in c] for i in c])
        Zd = np.array([[D[i].get(j, 0) for j in c] for i in c])
        Zm = np.array([[M[i].get(j, 0) for j in c] for i in c])
        Xs = np.where(self.X == 0, 1, self.X)
        self.A, self.Ad, self.Am = Z / Xs, Zd / Xs, Zm / Xs
        self.L = np.linalg.inv(np.eye(n) - self.Ad)
        self.Lm = self.Am @ self.L
        self.v = np.array([T['9690'][k] for k in c]) / Xs
        self.Lv = self.v[:, None] * self.L
        self.Fd = np.array([[D[i].get(f, 0) for f in FD] for i in c])
        self.fm_direct = np.array([sum(M[i].get(f, 0) for i in c) for f in FD])
        self.fd_total = np.array([sum(T[i].get(f, 0) for i in c) for f in FD])


def write_level(path, lv, meta_year, fd_names, rowname_extra, colname_extra, title_suffix):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    c, nm = lv.codes, lv.names
    bold = Font(bold=True)

    def sheet(title, head, unit, cols, colnames, rows):
        ws = wb.create_sheet(title)
        ws.append([head + title_suffix]); ws['A1'].font = bold
        ws.append([meta_year]); ws.append(['생산자가격']); ws.append([unit])
        ws.append(['상품', None] + cols)
        ws.append([None, None] + colnames)
        for code, name, vals in rows:
            ws.append([code, name] + [float(x) for x in vals])
        ws.column_dimensions['B'].width = 28

    def trans_rows(tab, cols, extra_rows):
        out = []
        for k, n in zip(c, nm):
            out.append((k, n, [tab[k].get(j, 0) for j in cols]))
        for k in extra_rows:
            out.append((k, rowname_extra[k], [tab[k].get(j, 0) for j in cols]))
        return out

    tail_T = ['9090'] + FD + ['9190', '9290', '9310', '9321', '9322', '9329', '9331', '9332', '9390']
    tail_DM = ['9090'] + FD + ['9190', '9290']
    cols_T = c + tail_T
    cols_DM = c + tail_DM
    cn = lambda cols: nm + [colname_extra[k] for k in cols[len(c):]]
    sheet('A표_총거래표(생산자)', '투입산출표_총거래표', '단위 : 백만원', cols_T, cn(cols_T),
          trans_rows(lv.T, cols_T, ['9590'] + VA_ROWS + ['9690', '9790']))
    sheet('A표_수입거래표(생산자)', '투입산출표_수입거래표', '단위 : 백만원', cols_DM, cn(cols_DM),
          trans_rows(lv.M, cols_DM, ['9590']))
    sheet('A표_국산거래표(생산자)', '투입산출표_국산거래표', '단위 : 백만원', cols_DM, cn(cols_DM),
          trans_rows(lv.D, cols_DM, ['9590']))

    Xs = np.where(lv.X == 0, 1, lv.X)
    def coef_rows(mat, total_name, extra=None):
        out = [(k, n, list(mat[i]) + [mat[i].sum()]) for i, (k, n) in enumerate(zip(c, nm))]
        return out
    # 총투입계수
    rowsA = [(k, n, list(lv.A[i]) + [lv.T[k].get('9090', 0) / 1]) for i, (k, n) in enumerate(zip(c, nm))]
    rowsA = [(k, n, list(lv.A[i]) + [np.nan]) for i, (k, n) in enumerate(zip(c, nm))]
    rowsA = [(k, n, list(lv.A[i]) + [lv.A[i].sum()]) for i, (k, n) in enumerate(zip(c, nm))]
    for k in ['9590'] + VA_ROWS + ['9690', '9790']:
        vals = np.array([lv.T[k].get(j, 0) for j in c]) / Xs
        rowsA.append((k, rowname_extra[k], list(vals) + [vals.sum()]))
    sheet('총투입계수(A)', '투입산출표_총투입계수표', '단위 : 계수(무단위)', c + ['9090'], nm + ['중간수요계'], rowsA)
    for title, head, mat in [('수입투입계수(Am)', '투입산출표_수입투입계수표', lv.Am),
                             ('국산투입계수(Ad)', '투입산출표_국산투입계수표', lv.Ad)]:
        r = coef_rows(mat, None)
        r.append(('9590', '소계', list(mat.sum(axis=0)) + [mat.sum()]))
        sheet(title, head, '단위 : 계수(무단위)', c + ['9090'], nm + ['중간수요계'], r)
    # 생산유발계수 + 영향력/감응도
    L = lv.L; n = len(c)
    colsum, rowsum = L.sum(axis=0), L.sum(axis=1)
    bl, fl = colsum / colsum.mean(), rowsum / rowsum.mean()
    r = [(k, nm_, list(L[i]) + [rowsum[i], fl[i]]) for i, (k, nm_) in enumerate(zip(c, nm))]
    r.append(('9590', '열합', list(colsum) + [rowsum.sum(), np.nan]))
    r.append(('9801', '영향력계수', list(bl) + [np.nan, np.nan]))
    sheet('생산유발계수', '투입산출표_생산유발계수표', '단위 : 계수(무단위)', c + ['9090', '9802'], nm + ['행합', '감응도계수'],
          [(a, b, [0 if (isinstance(x, float) and np.isnan(x)) else x for x in v]) for a, b, v in r])
    for title, head, mat in [('수입유발계수', '투입산출표_수입유발계수표', lv.Lm),
                             ('부가가치유발계수', '투입산출표_부가가치유발계수표', lv.Lv)]:
        r = [(k, nm_, list(mat[i]) + [mat[i].sum()]) for i, (k, nm_) in enumerate(zip(c, nm))]
        r.append(('9590', '열합', list(mat.sum(axis=0)) + [mat.sum()]))
        sheet(title, head, '단위 : 계수(무단위)', c + ['9090'], nm + ['행합'], r)
    # 최종수요 항목별 유발액
    Fd = lv.Fd
    for title, head, mat, direct in [('최종수요 항목별 생산유발액', '투입산출표_최종수요 항목별 생산유발액', L @ Fd, None),
                                     ('최종수요 항목별 수입유발액', '투입산출표_최종수요 항목별 수입유발액', lv.Lm @ Fd, lv.fm_direct),
                                     ('최종수요 항목별 부가가치유발액', '투입산출표_최종수요 항목별 부가가치유발액', lv.Lv @ Fd, None)]:
        r = [(k, nm_, list(mat[i]) + [mat[i].sum()]) for i, (k, nm_) in enumerate(zip(c, nm))]
        colsum = mat.sum(axis=0)
        if direct is not None:
            colsum = colsum + direct
        tot = colsum.sum()
        r.append(('9819', '열합', list(colsum) + [tot]))
        r.append(('9812', '구성비(%)', list(colsum / tot * 100) + [100.0]))
        denom = lv.fd_total
        r.append(('9811', '유발계수', list(colsum / np.where(denom == 0, 1, denom)) + [tot / denom.sum()]))
        sheet(title, head, '단위 : 백만원', FD + ['9190'], fd_names + ['최종수요계'], r)
    wb.save(path)


def main(src, outdir):
    wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
    T = read_table(wb, 'A표_총거래표(생산자)')
    D = read_table(wb, 'A표_국산거래표(생산자)')
    M = read_table(wb, 'A표_수입거래표(생산자)')
    meta_year = T['meta'][1]
    basic = [c for c in T['rows'] if c.isdigit() and int(c) < 9000]
    bname = {c: T['rownames'][c] for c in basic}
    colname_extra = {k: v.replace('\n', '') for k, v in T['colnames'].items()}
    rowname_extra = dict(T['rownames']); rowname_extra.update({k: v for k, v in M['rownames'].items()})
    fd_names = [colname_extra[f] for f in FD]

    def short(members):
        ns = [bname[m] for m in members]
        return ns[0] if len(ns) == 1 else (', '.join(ns) if len(ns) <= 3 else ', '.join(ns[:2]) + f' 외 {len(ns)-2}개')

    small = {}
    for b in basic:
        small.setdefault(b[:3], []).append(b)
    g_small = [(k, short(v), v) for k, v in small.items()]
    mid = {}
    for b in basic:
        mid.setdefault(b[:2], []).append(b)
    g_mid = [(k, MID_NAMES[k], v) for k, v in mid.items()]
    large = {}
    for b in basic:
        lc, ln = large_of(b[:2])
        large.setdefault(lc, (ln, []))[1].append(b)
    g_large = [(k, v[0], v[1]) for k, v in sorted(large.items())]
    g_basic = [(b, bname[b], [b]) for b in basic]

    # 검증: 기본부문을 다시 계산해 원표 계수와 비교
    lv = Level(g_basic, T['rows'], D['rows'], M['rows'])
    Lsheet = read_table(wb, '생산유발계수')['rows']
    Lorig = np.array([[Lsheet[i][j] for j in basic] for i in basic])
    print('기본부문 재계산 L 최대오차:', np.abs(lv.L - Lorig).max())
    fdm = read_table(wb, '최종수요 항목별 수입유발액')['rows']
    print('BOK 수입유발 열합(9111):', fdm['9819']['9111'], '재계산:', (lv.Lm @ lv.Fd).sum(axis=0)[0] + lv.fm_direct[0])

    title = {'small': '(통합소분류)', 'mid': '(통합중분류)', 'large': '(통합대분류)'}
    for key, groups, n in [('small', g_small, 165), ('mid', g_mid, 83), ('large', g_large, 33)]:
        assert len(groups) == n, (key, len(groups))
        agg = lambda tab: aggregate(tab, groups)
        lv = Level(groups, agg(T), agg(D), agg(M))
        path = os.path.join(outdir, f'io-2023-{key}.xlsx')
        write_level(path, lv, meta_year, fd_names, rowname_extra, colname_extra, f'({meta_year} 기준){title[key]}')
        print(key, n, '부문 →', path, '총산출 합계', lv.X.sum())

    with open(os.path.join(outdir, 'classification.csv'), 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.writer(f)
        w.writerow(['기본부문코드', '기본부문명', '소분류코드', '소분류명', '중분류코드', '중분류명', '대분류코드', '대분류명'])
        sname = {k: n for k, n, _ in g_small}
        for b in basic:
            lc, ln = large_of(b[:2])
            w.writerow([b, bname[b], b[:3], sname[b[:3]], b[:2], MID_NAMES[b[:2]], lc, ln])
    rows = []
    sname = {k: n for k, n, _ in g_small}
    for b in basic:
        lc, ln = large_of(b[:2])
        rows.append([b, bname[b], b[:3], sname[b[:3]], b[:2], MID_NAMES[b[:2]], lc, ln])
    with open(os.path.join(outdir, 'classification.json'), 'w', encoding='utf-8') as f:
        json.dump(rows, f, ensure_ascii=False)
    print('분류표 저장 완료')


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
