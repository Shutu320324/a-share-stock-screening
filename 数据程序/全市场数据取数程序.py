# -*- coding: utf-8 -*-
"""
沪深主板全市场数据表 —— 取数程序
作者：Claude（比赛中与 GPT 共用的原始数据；筛选各自独立）
口径见同目录《字段说明.md》。

用法：
    python 全市场数据取数程序.py            # 一次跑完（约 20～40 分钟，取决于网络）
    python 全市场数据取数程序.py --限时 160  # 最多跑 160 秒就保存进度退出，再次运行接着跑
依赖：requests、openpyxl（pip install requests openpyxl）

数据来源：
    股票名单  上海证券交易所 query.sse.com.cn、深圳证券交易所 www.szse.cn（官方名单，决定研究范围）
    财务数据  东方财富数据中心 datacenter-web.eastmoney.com（利润表、资产负债表、现金流量表、业绩报表）
    行情      腾讯财经 qt.gtimg.cn（当天）、web.ifzq.gtimg.cn（历史日 K 线）
"""
import csv, datetime as dt, json, os, sys, threading, time, collections
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests

JST = dt.timezone(dt.timedelta(hours=9))
目录 = os.path.dirname(os.path.abspath(__file__))
缓存目录 = os.path.join(目录, '原始数据缓存')
输出表 = os.path.join(目录, '全市场数据表.csv')
自检文件 = os.path.join(目录, '自检报告_程序自动生成.md')
os.makedirs(缓存目录, exist_ok=True)

开始时间 = time.time()
限时秒 = None
if '--限时' in sys.argv:
    限时秒 = float(sys.argv[sys.argv.index('--限时') + 1])


class 超时(Exception):
    pass


def 检查时间():
    if 限时秒 and time.time() - 开始时间 > 限时秒:
        raise 超时()


def 现在():
    return dt.datetime.now(JST)


_local = threading.local()


def 会话():
    if not hasattr(_local, 's'):
        _local.s = requests.Session()
        _local.s.headers['User-Agent'] = 'Mozilla/5.0'
    return _local.s


def 请求(url, 重试=6, **kw):
    """带重试的 GET。网络偶尔会断开连接，所以失败后等一会儿再试。"""
    err = None
    for i in range(重试):
        try:
            r = 会话().get(url, timeout=40, **kw)
            r.raise_for_status()
            return r
        except Exception as e:  # noqa
            err = e
            time.sleep(2 * (i + 1))
    raise err


def 读缓存(名):
    p = os.path.join(缓存目录, 名)
    if os.path.exists(p):
        with open(p, encoding='utf-8') as f:
            return json.load(f)
    return None


def 写缓存(名, 数据):
    p = os.path.join(缓存目录, 名)
    tmp = p + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump(数据, f, ensure_ascii=False)
    os.replace(tmp, p)


def 今天():
    return 现在().strftime('%Y-%m-%d')


# ---------------------------------------------------------------- 1. 官方名单
def 取官方名单():
    名 = f'官方名单_{今天()}.json'
    c = 读缓存(名)
    if c:
        return c
    名单 = {}
    # 上交所主板 A 股（STOCK_TYPE=1；科创板是另一个类型，不在内）
    p, 全部 = 1, []
    while True:
        r = 请求('https://query.sse.com.cn/sseQuery/commonQuery.do', params={
            'sqlId': 'COMMON_SSE_CP_GPJCTPZ_GPLB_GP_L', 'STOCK_TYPE': '1', 'REG_PROVINCE': '', 'CSRC_CODE': '',
            'STOCK_CODE': '', 'COMPANY_STATUS': '2,4,5,7,8', 'type': 'inParams', 'isPagination': 'true',
            'pageHelp.cacheSize': '1', 'pageHelp.beginPage': str(p), 'pageHelp.pageSize': '500',
            'pageHelp.pageNo': str(p)}, headers={'Referer': 'https://www.sse.com.cn/'})
        d = r.json()['pageHelp']
        全部 += d['data']
        if len(全部) >= int(d['total']) or not d['data']:
            break
        p += 1
        time.sleep(1)
    for x in 全部:
        ld = x.get('LIST_DATE', '')
        ld = f'{ld[:4]}-{ld[4:6]}-{ld[6:8]}' if len(ld) == 8 else ''
        名单['SH' + x['A_STOCK_CODE']] = {'代码': x['A_STOCK_CODE'], '交易所': '上交所', '名称': x['SEC_NAME_CN'], '上市日期': ld}
    # 深交所：官方 Excel 名单，只取“主板”
    import openpyxl, io
    r = 请求('https://www.szse.cn/api/report/ShowReport?SHOWTYPE=xlsx&CATALOGID=1110&TABKEY=tab1',
           headers={'Referer': 'https://www.szse.cn/market/product/stock/list/index.html'})
    ws = openpyxl.load_workbook(io.BytesIO(r.content)).active
    rows = list(ws.iter_rows(values_only=True))
    hdr = [str(h).replace(' ', '') for h in rows[0]]
    for row in rows[1:]:
        x = dict(zip(hdr, row))
        if x.get('板块') != '主板' or not x.get('A股代码'):
            continue
        code = str(x['A股代码']).zfill(6)
        名单['SZ' + code] = {'代码': code, '交易所': '深交所', '名称': str(x.get('A股简称', '')).replace(' ', ''),
                          '上市日期': str(x.get('A股上市日期', ''))[:10]}
    写缓存(名, 名单)
    return 名单


# ---------------------------------------------------------------- 2. 财务数据
报表 = {
    '利润表': ('RPT_DMSK_FN_INCOME', 'REPORT_DATE',
            'SECUCODE,SECURITY_NAME_ABBR,INDUSTRY_NAME,NOTICE_DATE,REPORT_DATE,TOTAL_OPERATE_INCOME,PARENT_NETPROFIT,DEDUCT_PARENT_NETPROFIT,PARENT_NETPROFIT_RATIO'),
    '资产负债表': ('RPT_DMSK_FN_BALANCE', 'REPORT_DATE',
              'SECUCODE,NOTICE_DATE,REPORT_DATE,TOTAL_ASSETS,TOTAL_LIABILITIES,DEBT_ASSET_RATIO,ACCOUNTS_RECE,INVENTORY'),
    '现金流量表': ('RPT_DMSK_FN_CASHFLOW', 'REPORT_DATE', 'SECUCODE,NOTICE_DATE,REPORT_DATE,NETCASH_OPERATE'),
    '业绩报表': ('RPT_LICO_FN_CPD', 'REPORTDATE', 'SECUCODE,NOTICE_DATE,REPORTDATE,BPS,XSMLL'),
}


def 季末(d):
    """d 当天或之前最近的季末日期。"""
    for md in ('12-31', '09-30', '06-30', '03-31'):
        x = dt.date.fromisoformat(f'{d.year}-{md}')
        if x <= d:
            return x
    return dt.date(d.year - 1, 12, 31)


def 报告期列表():
    """需要的报告期：最近 4 个季末（每家公司的“最新报告期”只可能是其中之一）、它们的上年同期、最近 3 个完整年度。"""
    t = 现在().date()
    候选, d = [], 季末(t)
    for _ in range(4):
        候选.append(d.isoformat())
        d = 季末(d - dt.timedelta(days=1))
    年报 = [f'{y}-12-31' for y in range(t.year - 3, t.year + 1) if dt.date(y, 12, 31) <= t][-3:]
    return sorted(set(候选) | {同期(x) for x in 候选} | set(年报))


def 取一期(表名, 期):
    rep, 日期字段, 列 = 报表[表名]
    名 = f'财务_{表名}_{期}.json'
    c = 读缓存(名)
    期日 = dt.date.fromisoformat(期)
    # 报告期在 15 个月以前的，内容基本不再变，缓存长期有效；近期的每天重取一次（会有新披露和更正）
    if c and (c['取数日期'] == 今天() or (现在().date() - 期日).days > 460):
        return c
    def 页(p):
        r = 请求('https://datacenter-web.eastmoney.com/api/data/v1/get', params={
            'reportName': rep, 'columns': 列, 'filter': f"({日期字段}='{期}')",
            'pageSize': 500, 'pageNumber': p, 'sortColumns': 'SECUCODE', 'sortTypes': 1}).json()
        res = r.get('result') or {}
        return res.get('data') or [], res.get('pages') or 1
    检查时间()
    行, 页数 = 页(1)
    if 页数 > 1:
        with ThreadPoolExecutor(4) as ex:
            for d_, _ in ex.map(页, range(2, 页数 + 1)):
                行 += d_
    c = {'取数日期': 今天(), '取数时间': 现在().strftime('%Y-%m-%d %H:%M'), '接口': rep, '报告期': 期, '行': 行}
    写缓存(名, c)
    return c


def 整理(行):
    """按代码整理；同一代码同一报告期有多条时，取公告日期最晚的一条，并记下重复数。"""
    d, 重复 = {}, 0
    for x in 行:
        k = x['SECUCODE'].split('.')[1] + x['SECUCODE'].split('.')[0]  # SH600000
        if k in d:
            重复 += 1
            if (x.get('NOTICE_DATE') or '') <= (d[k].get('NOTICE_DATE') or ''):
                continue
        d[k] = x
    return d, 重复


# ---------------------------------------------------------------- 3. 行情
def 取当天行情(名单):
    名 = f'行情_{今天()}.json'
    c = 读缓存(名) or {}
    键 = [k for k in 名单 if k not in c]
    for i in range(0, len(键), 50):
        检查时间()
        批 = 键[i:i + 50]
        t = 请求('https://qt.gtimg.cn/q=' + ','.join(k.lower() for k in 批)).content.decode('gbk', 'replace')
        for line in t.strip().split(';'):
            if '="' not in line:
                continue
            k, v = line.strip().split('="')
            f = v.rstrip('"').split('~')
            if len(f) > 73:
                c[k[2:].upper()] = f
        for k in 批:
            c.setdefault(k, None)  # 腾讯没返回的记为 None
        写缓存(名, c)
        time.sleep(0.3)
    return c


def 取K线(名单, 行情日):
    """取不复权日 K 线（最近 25 个交易日）。成交额估算和涨跌幅都用它；涨跌幅另查除权除息日期来保证正确。
    （腾讯的前复权接口连续请求后会被限流，所以不用。）连续失败时先停下，下次运行再补。"""
    结果 = {}
    for 类型, 模板, 键名, 重试 in (
            ('不复权', 'https://web.ifzq.gtimg.cn/appstock/app/kline/kline?param={},day,,,25', 'day', 6),):
        名 = f'K线{类型}_{行情日}.json'
        c = 读缓存(名) or {}
        键 = [k for k in 名单 if k not in c]
        失败 = 0

        def 一只(k):
            d = 请求(模板.format(k.lower()), 重试=重试).json().get('data', {}).get(k.lower(), {})
            return k, d.get(键名) or d.get('day') or []

        if 键:
            ex = ThreadPoolExecutor(4)
            futs = [ex.submit(一只, k) for k in 键]
            完成 = 0
            try:
                for fu in as_completed(futs):
                    try:
                        k, v = fu.result()
                        c[k] = v
                        完成 += 1
                        失败 = 0
                    except Exception:
                        失败 += 1
                    if 完成 and 完成 % 200 == 0:
                        print(f'K线{类型}进度', len(c), flush=True)
                        写缓存(名, c)
                    if 失败 >= 20:  # 连续 20 只失败，说明被限流了，先停下，下次再补
                        print(f'K线{类型}：连续失败，暂停，已取 {len(c)} 只', flush=True)
                        break
                    if 限时秒 and time.time() - 开始时间 > 限时秒:
                        break
            finally:
                for f2 in futs:
                    f2.cancel()
                ex.shutdown(wait=False, cancel_futures=True)
                写缓存(名, c)
            if 限时秒 and time.time() - 开始时间 > 限时秒:
                raise 超时()
        结果[类型] = c
    return 结果


def 取除权除息(行情日):
    """近两个月内的除权除息日期（东方财富 分红送配明细）。区间内除过权的股票，不复权涨跌幅不能用。"""
    名 = f'除权除息_{行情日}.json'
    c = 读缓存(名)
    if c:
        return c
    起 = (dt.date.fromisoformat(行情日) - dt.timedelta(days=62)).isoformat()
    行, p = [], 1
    while True:
        r = 请求('https://datacenter-web.eastmoney.com/api/data/v1/get', params={
            'reportName': 'RPT_SHAREBONUS_DET', 'columns': 'SECUCODE,EX_DIVIDEND_DATE,IMPL_PLAN_PROFILE',
            'filter': f"(EX_DIVIDEND_DATE>='{起}')(EX_DIVIDEND_DATE<='{行情日}')",
            'pageSize': 500, 'pageNumber': p}).json()
        res = r.get('result') or {}
        行 += res.get('data') or []
        if p >= (res.get('pages') or 1):
            break
        p += 1
    d = collections.defaultdict(list)
    for x in 行:
        a, b = x['SECUCODE'].split('.')
        d[b + a].append({'除权除息日': (x.get('EX_DIVIDEND_DATE') or '')[:10], '方案': x.get('IMPL_PLAN_PROFILE')})
    写缓存(名, d)
    return d


def 读人工更正():
    """同目录《人工更正.csv》：核实过的接口错误，每条附财报出处。程序每次运行自动套用。
    列：股票代码,报告期,字段,更正值,原值,依据,核对人,日期
    字段填东方财富字段名（如 PARENT_NETPROFIT、DEDUCT_PARENT_NETPROFIT），或“除权除息日”（报告期留空，更正值填日期）。"""
    p = os.path.join(目录, '人工更正.csv')
    if not os.path.exists(p):
        return []
    with open(p, encoding='utf-8-sig') as f:
        return [r for r in csv.DictReader(f) if r.get('股票代码')]


更正提醒 = []


def 套用人工更正(更正, 名单, 财务, 除权):
    """财务类更正只在接口值仍等于“原值”时套用；接口值已等于更正值，或变成第三个数，都写进自检报告提醒复查。"""
    已用 = collections.defaultdict(list)  # 名单键 -> 说明
    for u in 更正:
        code = u['股票代码'].strip().zfill(6)
        k = next((x for x in 名单 if x[2:] == code), None)
        if not k:
            continue
        if u['字段'] == '除权除息日':
            if not any(e['除权除息日'] == u['更正值'] for e in 除权.get(k, [])):
                除权.setdefault(k, []).append({'除权除息日': u['更正值'], '方案': '人工补充：' + u['依据']})
            已用[k].append(f'人工补充除权除息日 {u["更正值"]}')
            continue
        for 表名 in 财务:
            row = 财务[表名].get(u['报告期'], {}).get(k)
            if row is None or u['字段'] not in row:
                continue
            现值, 原值, 改值 = 数(row[u['字段']]), 数(u['原值']), 数(u['更正值'])
            if 现值 is not None and 改值 is not None and abs(现值 - 改值) < 0.01:
                更正提醒.append(f'{code} {u["报告期"]} {u["字段"]}：接口值已等于更正值，这条更正可以删除')
                已用[k].append(f'人工更正 {u["报告期"]} {u["字段"]}：接口已修复')
            elif 现值 is not None and 原值 is not None and abs(现值 - 原值) < 0.01:
                row[u['字段']] = 改值
                row['_人工更正'] = True
                已用[k].append(f'人工更正 {u["报告期"]} {u["字段"]}：{u["原值"]} → {u["更正值"]}（{u["依据"]}）')
            else:
                更正提醒.append(f'{code} {u["报告期"]} {u["字段"]}：接口值 {现值} 既不是原值 {u["原值"]} 也不是更正值 {u["更正值"]}，未套用，请复查（公司可能再次更正，或接口有变）')
                已用[k].append(f'人工更正 {u["报告期"]} {u["字段"]}：接口值已变化，未套用，待复查')
    return 已用


def 取交易日历(行情日):
    """用上证指数的日 K 线确定市场交易日，近 20 日的统计窗口统一按它来定。"""
    名 = f'交易日历_{行情日}.json'
    c = 读缓存(名)
    if c:
        return c
    d = 请求('https://web.ifzq.gtimg.cn/appstock/app/kline/kline?param=sh000001,day,,,40').json()
    日 = [x[0] for x in d['data']['sh000001']['day'] if x[0] <= 行情日]
    写缓存(名, 日)
    return 日


# ---------------------------------------------------------------- 4. 计算
def 数(x):
    try:
        return None if x is None or x == '' else float(x)
    except (TypeError, ValueError):
        return None


def 同期(期):
    return str(int(期[:4]) - 1) + 期[4:]


def 上年年报(期):
    return f'{int(期[:4]) - 1}-12-31'


金融行业 = ('银行', '证券', '保险', '多元金融')


def 生成(名单, 财务, 行情, K线, 行情日, 重复统计, 除权, 日历, 更正说明):
    期表 = 报告期列表()
    最近年报 = sorted([p for p in 期表 if p.endswith('12-31')])
    采集时间 = 现在().strftime('%Y-%m-%d %H:%M')
    表 = []
    for k in sorted(名单):
        基 = 名单[k]
        说明 = []
        r = collections.OrderedDict()
        r['股票代码'] = 基['代码']
        r['股票名称'] = 基['名称']
        r['交易所'] = 基['交易所']
        r['上市日期'] = 基['上市日期']
        r['是否ST'] = '是' if 'ST' in 基['名称'].upper() else '否'

        def 取(表名, 期, 字段):
            row = 财务[表名].get(期, {}).get(k)
            if row is None:
                return None, ('上市晚于该报告期' if 基['上市日期'] and 基['上市日期'] > 期 else '接口未返回该公司该期数据')
            v = 数(row.get(字段))
            return v, (None if v is not None else '接口字段为空')

        # 该公司最新已披露的报告期（逐家判断，不假定所有公司同一期）
        最新 = None
        for 期 in sorted(期表, reverse=True):
            if 财务['利润表'].get(期, {}).get(k):
                最新 = 期
                break
        行业 = ''
        if 最新:
            行业 = 财务['利润表'][最新][k].get('INDUSTRY_NAME') or ''
        r['所属行业_东方财富'] = 行业
        r['是否金融'] = '是' if any(s in 行业 for s in 金融行业) else '否'
        r['最新报告期'] = 最新 or ''
        r['最新报告公告日期'] = (财务['利润表'][最新][k].get('NOTICE_DATE') or '')[:10] if 最新 else ''
        if not 最新:
            说明.append('财务：近三年各期接口均未返回')

        # 营业收入、归母净利润（年初至报告期末累计）及同比
        for 名, 字段 in (('营业收入', 'TOTAL_OPERATE_INCOME'), ('归母净利润', 'PARENT_NETPROFIT')):
            cur = prev = None
            if 最新:
                cur, w1 = 取('利润表', 最新, 字段)
                prev, w2 = 取('利润表', 同期(最新), 字段)
            r[f'{名}_最新报告期累计'] = cur
            r[f'{名}_上年同期累计'] = prev
            if cur is not None and prev is not None and prev > 0:
                r[f'{名}同比_百分比'] = round((cur - prev) / prev * 100, 2)
            else:
                r[f'{名}同比_百分比'] = None
                if 最新:
                    说明.append(f'{名}同比：' + ('计算条件不成立（上年同期≤0）' if prev is not None and prev <= 0 else '缺上年同期或本期数据'))

        # 上年同期数据版本：东方财富常用本期报告里的“上年同期比较数”覆盖上年数据，公告日期会变成本期的日期
        if 最新:
            上 = 财务['利润表'].get(同期(最新), {}).get(k)
            本公告 = (财务['利润表'][最新][k].get('NOTICE_DATE') or '')[:10]
            if 上 is None:
                r['上年同期数据版本'] = ''
            else:
                上公告 = (上.get('NOTICE_DATE') or '')[:10]
                # 上年同期那条记录如果是在本期结束之后才公告的，只能来自本期报告的比较栏；否则推定为上年原始报告。
                # 这是根据公告日期推断的，不是核对原文得出的，所以写“推定”
                if 上公告 and 上公告 > 最新:
                    r['上年同期数据版本'] = f'推定为本期报告的比较数（记录公告日 {上公告}）'
                else:
                    r['上年同期数据版本'] = f'推定为上年原始报告（记录公告日 {上公告 or "空"}）'
                if 上.get('_人工更正'):
                    r['上年同期数据版本'] += '，已人工更正'
        else:
            r['上年同期数据版本'] = ''

        # 追溯调整检查：东方财富公布的同比用的是本期报告里调整后的上年数据；和我们用上年原始报告算的同比对不上，
        # 说明上年数据被追溯调整过（常见于同一控制下的收购），近一年利润的三个组成部分口径不完全一致
        r['疑似追溯调整'] = '否'
        if 最新 and r['归母净利润同比_百分比'] is not None:
            公布 = 数(财务['利润表'][最新][k].get('PARENT_NETPROFIT_RATIO'))
            已更正 = any(财务['利润表'].get(p_, {}).get(k, {}).get('_人工更正') for p_ in (最新, 同期(最新)))
            if 公布 is not None and abs(公布 - r['归母净利润同比_百分比']) > 1 and not 已更正:
                r['疑似追溯调整'] = '是'
                说明.append(f'归母净利润同比：按上年原始报告算 {r["归母净利润同比_百分比"]}%，东方财富公布 {round(公布, 2)}%，上年数据可能经过追溯调整，近一年利润口径不完全一致')

        # 近一年（滚动四个季度）= 上年年报 + 本期累计 − 上年同期累计；最新期是年报时直接用年报
        for 名, 字段 in (('归母净利润', 'PARENT_NETPROFIT'), ('扣非净利润', 'DEDUCT_PARENT_NETPROFIT')):
            a = b = c_ = None
            if 最新:
                if 最新.endswith('12-31'):
                    a, w = 取('利润表', 最新, 字段)
                    ttm = a
                    b = c_ = None
                    if a is None:
                        说明.append(f'近一年{名}：{w}')
                else:
                    a, wa = 取('利润表', 上年年报(最新), 字段)
                    b, wb = 取('利润表', 最新, 字段)
                    c_, wc = 取('利润表', 同期(最新), 字段)
                    ttm = a + b - c_ if None not in (a, b, c_) else None
                    if ttm is None:
                        缺 = [f'{n}（{w}）' for n, v, w in (('上年年报', a, wa), ('本期累计', b, wb), ('上年同期累计', c_, wc)) if v is None]
                        说明.append(f'近一年{名}：缺' + '、'.join(缺))
            else:
                ttm = None
            r[f'近一年{名}'] = ttm
            r[f'近一年{名}_组成_上年年报'] = a
            r[f'近一年{名}_组成_本期累计'] = b
            r[f'近一年{名}_组成_上年同期累计'] = c_
        g, kf = r['近一年归母净利润'], r['近一年扣非净利润']
        if g is not None and kf is not None and g > 0:
            r['扣非占归母_百分比'] = round(kf / g * 100, 2)
        else:
            r['扣非占归母_百分比'] = None
            if g is not None and g <= 0:
                说明.append('扣非占归母：计算条件不成立（近一年归母净利润≤0）')

        # 经营现金流：最近三个完整年度分别列出，再加最新报告期累计
        年份 = 最近年报[-3:]
        合计, 齐 = 0.0, True
        for 期 in 年份:
            v, w = 取('现金流量表', 期, 'NETCASH_OPERATE')
            r[f'经营现金流_{期[:4]}年'] = v
            if v is None:
                齐 = False
                说明.append(f'经营现金流{期[:4]}年：{w}')
            else:
                合计 += v
        r['近三年经营现金流合计'] = 合计 if 齐 else None
        r['经营现金流_最新报告期累计'] = 取('现金流量表', 最新, 'NETCASH_OPERATE')[0] if 最新 else None

        # 资产负债表（最新报告期）
        if 最新:
            r['资产负债率_百分比'], w = 取('资产负债表', 最新, 'DEBT_ASSET_RATIO')
            for 名, 字段 in (('应收账款', 'ACCOUNTS_RECE'), ('存货', 'INVENTORY')):
                r[名] = 取('资产负债表', 最新, 字段)[0]
                r[f'{名}_上年同期'] = 取('资产负债表', 同期(最新), 字段)[0]
            r['每股净资产'] = 取('业绩报表', 最新, 'BPS')[0]
            r['毛利率_百分比'] = 取('业绩报表', 最新, 'XSMLL')[0]
            r['毛利率_上年同期_百分比'] = 取('业绩报表', 同期(最新), 'XSMLL')[0]
        else:
            for f_ in ('资产负债率_百分比', '应收账款', '应收账款_上年同期', '存货', '存货_上年同期', '每股净资产',
                       '毛利率_百分比', '毛利率_上年同期_百分比'):
                r[f_] = None

        # 行情
        q = 行情.get(k)
        价 = 总股本 = None
        if q:
            价 = 数(q[3])
            总股本 = 数(q[73])
            日 = q[30][:8]
            日 = f'{日[:4]}-{日[4:6]}-{日[6:8]}' if len(日) == 8 else ''
            r['交易状态'] = '正常交易' if (日 == 行情日 and (数(q[6]) or 0) > 0) else '行情日无成交（可能停牌）'
        else:
            r['交易状态'] = '腾讯行情未返回'
            说明.append('行情：腾讯未返回')
        r['股价'] = 价
        r['行情日期'] = 行情日
        r['总股本'] = 总股本
        r['总市值'] = round(价 * 总股本, 0) if 价 and 总股本 else None
        if r['每股净资产'] and 总股本:
            r['归母净资产_估算'] = round(r['每股净资产'] * 总股本, 0)
        else:
            r['归母净资产_估算'] = None
        if r['总市值'] and g is not None and g > 0:
            r['市盈率_近一年'] = round(r['总市值'] / g, 2)
        else:
            r['市盈率_近一年'] = None
            if g is not None and g <= 0:
                说明.append('市盈率：计算条件不成立（近一年归母净利润≤0）')
        if 价 and r['每股净资产'] is not None and r['每股净资产'] > 0:
            r['市净率'] = round(价 / r['每股净资产'], 2)
        else:
            r['市净率'] = None
            if r['每股净资产'] is not None and r['每股净资产'] <= 0:
                说明.append('市净率：计算条件不成立（每股净资产≤0）')

        # 近 20 个交易日：成交额估算、涨跌幅（都用不复权价；涨跌幅区间内若除权除息则不算）
        不复权 = K线['不复权'].get(k)
        窗口 = 日历[-20:]
        基准日 = 日历[-21] if len(日历) >= 21 else None
        if 不复权:
            按日 = {x[0]: x for x in 不复权}
            有效 = [按日[d] for d in 窗口 if d in 按日 and 数(按日[d][5])]
            额 = [数(x[5]) * 100 * (数(x[2]) + 数(x[3]) + 数(x[4])) / 3 for x in 有效]
            r['近20日平均成交额_估算'] = round(sum(额) / len(额), 0) if 额 else None
            r['近20日有成交天数'] = len(有效)
            if len(有效) < 20:
                说明.append(f'近20日成交：{窗口[0]}至{窗口[-1]}的20个交易日中只有{len(有效)}天有成交，均额只按有成交的日子算')
            起, 止 = 按日.get(基准日), 按日.get(行情日)
            if not 基准日 or not 起 or not 止 or not 数(起[2]) or not 数(止[5]):
                r['近20日涨跌幅_百分比'] = None
                说明.append(f'近20日涨跌幅：基准日{基准日}或行情日{行情日}无成交，不算')
            else:
                区间除权 = [e for e in 除权.get(k, []) if 基准日 < e['除权除息日'] <= 行情日]
                if 区间除权:
                    r['近20日涨跌幅_百分比'] = None
                    说明.append('近20日涨跌幅：区间内除权除息（' + '、'.join(e['除权除息日'] + ' ' + str(e['方案']) for e in 区间除权) + '），不复权价不可比')
                else:
                    r['近20日涨跌幅_百分比'] = round((数(止[2]) / 数(起[2]) - 1) * 100, 2)
        else:
            r['近20日平均成交额_估算'] = r['近20日有成交天数'] = r['近20日涨跌幅_百分比'] = None
            说明.append('历史K线：未取到')
        说明 += 更正说明.get(k, [])

        r['缺失与异常说明'] = '；'.join(说明)
        r['采集时间_日本时间'] = 采集时间
        表.append(r)
    return 表


def 格式(k, v):
    """金额保留 2 位小数，百分比和比率保留 2 位，股数取整；None 写成空格子。"""
    if v is None:
        return ''
    if isinstance(v, float):
        if k in ('总股本', '总市值', '归母净资产_估算', '近20日平均成交额_估算') or k.startswith('近20日有成交'):
            return str(int(round(v)))
        return f'{v:.2f}'.rstrip('0').rstrip('.') if abs(v) < 1e15 else str(v)
    return v


def 写表(表):
    tmp = 输出表 + '.tmp'
    with open(tmp, 'w', newline='', encoding='utf-8-sig') as f:  # utf-8-sig：Excel 直接打开不乱码
        w = csv.DictWriter(f, fieldnames=list(表[0].keys()))
        w.writeheader()
        for r in 表:
            w.writerow({k: 格式(k, v) for k, v in r.items()})
    os.replace(tmp, 输出表)


def 自检(名单, 财务, 表, 重复统计, 行情日, 行情):
    n = len(名单)
    L = [f'# 全市场数据表 自检报告（程序自动生成）', '',
         f'- 生成时间（日本时间）：{现在().strftime("%Y-%m-%d %H:%M")}',
         f'- 行情日期：{行情日}', '', '## 覆盖情况', '',
         f'- 官方名单（应覆盖）：{n} 家（上交所 {sum(1 for v in 名单.values() if v["交易所"]=="上交所")}，深交所 {sum(1 for v in 名单.values() if v["交易所"]=="深交所")}）',
         f'- 数据表行数：{len(表)}']
    无财务 = [r for r in 表 if not r['最新报告期']]
    L.append(f'- 取到财务数据：{n - len(无财务)} 家；没有任何一期财务数据：{len(无财务)} 家' +
             (('：' + '、'.join(f'{r["股票代码"]}{r["股票名称"]}' for r in 无财务[:30])) if 无财务 else ''))
    期分布 = collections.Counter(r['最新报告期'] for r in 表 if r['最新报告期'])
    L.append('- 各公司最新报告期分布：' + '，'.join(f'{k} {v} 家' for k, v in sorted(期分布.items(), reverse=True)))
    L += ['', '## 原始数据中的重复记录（同一代码同一报告期多条，已取公告日期最晚的一条）', '']
    有重复 = {k: v for k, v in 重复统计.items() if v}
    L.append('- 无' if not 有重复 else '\n'.join(f'- {k}：{v} 条' for k, v in 有重复.items()))
    L += ['', '## 各字段缺失家数', '', '| 字段 | 缺失家数 |', '|---|---|']
    for f_ in 表[0].keys():
        if f_ in ('缺失与异常说明',):
            continue
        m = sum(1 for r in 表 if r[f_] in (None, ''))
        if m:
            L.append(f'| {f_} | {m} |')
    # 独立对照：腾讯行情自带的滚动市盈率，是腾讯自己用它的财务数据算的，跟我们的“总市值 ÷ 近一年归母净利润”比
    对照, 偏差 = 0, []
    for r in 表:
        q = 行情.get(('SH' if r['交易所'] == '上交所' else 'SZ') + r['股票代码'])
        t = 数(q[39]) if q else None
        if not t or t <= 0 or r['市盈率_近一年'] is None:
            continue
        对照 += 1
        e = abs(r['市盈率_近一年'] - t) / t * 100
        if e > 2:
            偏差.append(f'{r["股票代码"]}{r["股票名称"]}：我们 {r["市盈率_近一年"]}，腾讯 {t}，相差 {e:.1f}%')
    L += ['', '## 独立对照：市盈率与腾讯行情自带的滚动市盈率', '',
          f'- 两边都有正市盈率的 {对照} 家中，相差超过 2% 的 {len(偏差)} 家' + ('：' if 偏差 else '')]
    L += [f'  - {x}' for x in 偏差[:30]]
    对照2, 偏差2 = 0, []
    for r in 表:
        q = 行情.get(('SH' if r['交易所'] == '上交所' else 'SZ') + r['股票代码'])
        t = 数(q[70]) if q and len(q) > 70 else None
        if t is None or r['近20日涨跌幅_百分比'] is None:
            continue
        对照2 += 1
        if abs(r['近20日涨跌幅_百分比'] - t) > 0.02:
            偏差2.append(f'{r["股票代码"]}{r["股票名称"]}：我们 {r["近20日涨跌幅_百分比"]}%，腾讯 {t}%')
    L += ['', '## 独立对照：近20日涨跌幅与腾讯行情第 70 项', '',
          f'- 两边都有值的 {对照2} 家中，相差超过 0.02 个百分点的 {len(偏差2)} 家' + ('：' if 偏差2 else '')]
    L += [f'  - {x}' for x in 偏差2[:30]]
    用更正 = [r for r in 表 if '人工' in (r['缺失与异常说明'] or '')]
    L += ['', '## 本次套用的人工更正（见《人工更正.csv》）', '', f'- {len(用更正)} 家' + ('：' + '、'.join(f'{r["股票代码"]}{r["股票名称"]}' for r in 用更正) if 用更正 else '')]
    L += ['- 需要复查的更正：' + ('无' if not 更正提醒 else '')] + [f'  - {x}' for x in 更正提醒]
    追溯 = [r for r in 表 if r.get('疑似追溯调整') == '是']
    L += ['', '## 疑似追溯调整', '', f'- 共 {len(追溯)} 家：' + '、'.join(f'{r["股票代码"]}{r["股票名称"]}' for r in 追溯[:60])]
    L += ['', '## 需要留意的情况（不是程序错误，是数据本身值得注意）', '']
    异常 = []
    for r in 表:
        g, kf = r['近一年归母净利润'], r['近一年扣非净利润']
        if g and kf and g > 0 and kf > g * 1.5:
            异常.append(f'{r["股票代码"]}{r["股票名称"]}：近一年扣非净利润是归母的 {kf/g:.1f} 倍')
        if r['资产负债率_百分比'] and r['资产负债率_百分比'] > 100:
            异常.append(f'{r["股票代码"]}{r["股票名称"]}：资产负债率 {r["资产负债率_百分比"]}%（资不抵债）')
    L.append(f'- 共 {len(异常)} 条' + ('（只列前 30 条）' if len(异常) > 30 else ''))
    L += [f'  - {x}' for x in 异常[:30]]
    with open(自检文件, 'w', encoding='utf-8') as f:
        f.write('\n'.join(L) + '\n')


def main():
    try:
        名单 = 取官方名单()
        print('官方名单', len(名单), flush=True)
        财务, 重复统计 = {}, {}
        for 表名 in 报表:
            财务[表名] = {}
            for 期 in 报告期列表():
                c = 取一期(表名, 期)
                财务[表名][期], 重复统计[f'{表名} {期}'] = 整理(c['行'])
        print('财务完成', flush=True)
        行情 = 取当天行情(名单)
        日期 = collections.Counter(f[30][:8] for f in 行情.values() if f)
        d = 日期.most_common(1)[0][0]
        行情日 = f'{d[:4]}-{d[4:6]}-{d[6:8]}'
        print('行情完成，行情日', 行情日, flush=True)
        K线 = 取K线(名单, 行情日)
        print('K线', {k: len(v) for k, v in K线.items()}, flush=True)
        除权 = 取除权除息(行情日)
        日历 = 取交易日历(行情日)
        更正说明 = 套用人工更正(读人工更正(), 名单, 财务, 除权)
        表 = 生成(名单, 财务, 行情, K线, 行情日, 重复统计, 除权, 日历, 更正说明)
        写表(表)
        自检(名单, 财务, 表, 重复统计, 行情日, 行情)
        print('完成', 输出表, flush=True)
    except 超时:
        print('达到限时，进度已保存，请再次运行继续。', flush=True)
        sys.exit(3)


if __name__ == '__main__':
    main()
