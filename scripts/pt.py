# -*- coding: utf-8 -*-
"""点表制作工具。只读写本机文件，不联网，不连设备。

  look    看一份表里有什么
  layout  看哪些设备的点和地址排法一样
  find    在标准点位库里找点
  draft   从协议表生成点位清单，附上候选标准点
  make    用填好的点位清单出点表（有错就不出）
  check   检查一张已有的点表
"""
import argparse, ast, csv, json, os, re, sys, warnings
from collections import Counter, OrderedDict
from decimal import Decimal, InvalidOperation

warnings.filterwarnings('ignore')
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass

COLS = ['点位标签*', '点位地址*', '是否只读*', '数据类型*', '单位', '点位描述', '上行映射表达式', '上行计算表达式',
        '下行映射表达式', '下行计算表达式', '补充说明', '点位拆分标签', '是否有效*']
LIST = ['拆分标签', '点名', '标准ID', '寄存器区', '地址', '位', '类型', '源单位', '倍率', '源含义', '取反', '表达式',
        '只读', '补充说明', '不做原因', '依据', '候选']
AREAS = ['线圈状态', '离散量输入', '保持寄存器', '输入寄存器']
WORDS = {'bit': 1, 'int16': 1, 'uint16': 1, 'int32': 2, 'uint32': 2, 'float': 2, 'double': 4}
TYPES = {'浮点数': 'float', '浮点': 'float', 'float32': 'float', 'real': 'float', 'single': 'float', 'float64': 'double',
         'lreal': 'double', 'int': 'int16', 'short': 'int16', 's16': 'int16', 'word': 'uint16', 'uint': 'uint16',
         'u16': 'uint16', 'dint': 'int32', 's32': 'int32', 'dword': 'uint32', 'udint': 'uint32', 'u32': 'uint32',
         'bool': 'bit', '布尔': 'bit', '位': 'bit'}
SPARE = ('备用', '预留', '保留', '废弃', 'spare', 'reserve')
FULL = '，；：（）＝｛｝［］“”‘’＋－＊／。'


def stop(msg):
    print('停下：' + msg)
    sys.exit(1)


def text(v):
    if v is None:
        return ''
    if isinstance(v, float) and v == int(v):
        v = int(v)
    return str(v).strip()


# ---------- 读写 ----------
def sheets(path):
    """返回 [(工作表名, 行列表)]，单元格都是文字。"""
    if not os.path.isfile(path):
        stop('找不到文件 ' + path)
    ext = os.path.splitext(path)[1].lower()
    if ext == '.xls':
        import xlrd
        wb = xlrd.open_workbook(path)
        return [(s.name, [[text(c) for c in s.row_values(i)] for i in range(s.nrows)]) for s in wb.sheets()]
    if ext in ('.xlsx', '.xlsm'):
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=True)
        return [(s.title, [[text(c) for c in r] for r in s.iter_rows(values_only=True)]) for s in wb.worksheets]
    if ext in ('.csv', '.txt'):
        raw = open(path, 'rb').read()
        for enc in ('utf-8-sig', 'gb18030'):
            try:
                body = raw.decode(enc)
                break
            except UnicodeDecodeError:
                pass
        else:
            stop('认不出文件编码：' + path)
        return [('csv', [[text(c) for c in r] for r in csv.reader(body.splitlines())])]
    stop('只认 xls、xlsx、csv。PDF 或图片里的表，先整理成这三种之一：' + path)


def table(path, sheet=None, head=1):
    all_ = sheets(path)
    if sheet:
        hit = [s for s in all_ if s[0] == sheet]
        if not hit:
            stop('没有工作表「%s」，有：%s' % (sheet, '、'.join(s[0] for s in all_)))
    else:
        hit = all_[:1]
    rows = hit[0][1]
    if len(rows) < head:
        stop('表是空的：' + path)
    names = rows[head - 1]
    out = []
    for i, r in enumerate(rows[head:], head + 1):
        if any(r):
            d = {n: (r[j] if j < len(r) else '') for j, n in enumerate(names) if n}
            d['_行'] = i
            out.append(d)
    return names, out


def load_lib(path):
    """标准点位库：至少要有「测点数字ID」「测点名称」，另可有「单位」「点位工作区间」「测点扩展名称」。"""
    names, rows = table(path)
    for need in ('测点数字ID', '测点名称'):
        if need not in names:
            stop('标准点位库缺「%s」这一列，现有列：%s' % (need, '、'.join(n for n in names if n)))
    lib = OrderedDict()
    for r in rows:
        k = r['测点数字ID']
        if k:
            lib.setdefault(k, {'id': k, 'name': r['测点名称'], 'ext': r.get('测点扩展名称', ''),
                               'unit': r.get('单位', '').strip('\\'), 'mean': r.get('点位工作区间', '')})
    return lib


# ---------- 含义 ----------
BAD = ('故障', '告警', '报警', '异常', '掉线', '离线', '中断', '跳闸', '失效', '过压', '欠压', '过流', '错误', '漏水', '断线', '失败', '失联', '超限', '过载', '过温')
GOOD = ('正常', '在线', '无异常', '无告警', '无故障', '无报警', '未告警', '未报警', '未漏水', '非漏水')
ON = ('合闸', '闭合', '运行', '启动', '投入', '导通')
OFF = ('分闸', '断开', '停止', '待机', '停机', '退出', '未运行')
YES = ('是', '有', '激活', '触发', '已触发', '动作')
NO = ('否', '无', '未激活', '未触发', '无动作')
PAIRS = [('自动', '手动'), ('远程', '就地'), ('远程', '本地'), ('开启', '关闭'), ('打开', '关闭'), ('启用', '禁用'), ('启用', '停用'), ('开机', '关机'), ('开', '关'), ('高电平', '低电平')]


def meanings(s):
    """'0,正常;1,告警' 或 '0=正常;1=告警' → {0:'正常',1:'告警'}；不是枚举返回空。"""
    out = OrderedDict()
    for part in re.split(r'[;；\n]', s or ''):
        m = re.match(r'\s*(-?\d+)\s*[=＝,，:：、\-]\s*(\S.*?)\s*$', part)
        if m:
            out[int(m.group(1))] = m.group(2)
    return out


def side(word, name):
    """把一个取值说明归到 (类别, 哪一边)，归不了返回 None。name 是点名。"""
    w = word.strip()
    if w in GOOD:
        return 'health', 1
    if any(b in w for b in BAD) and not w.startswith(('无', '未', '非')):
        return 'health', 0
    if w in ON:
        return 'run', 1
    if w in OFF:
        return 'run', 0
    if w in YES or w in NO:
        yes = w in YES
        if any(b in name for b in BAD):
            return 'health', 0 if yes else 1
        return 'yes', 1 if yes else 0
    for i, (a, b) in enumerate(PAIRS):
        if w == a:
            return 'pair%d' % i, 1
        if w == b:
            return 'pair%d' % i, 0
    return None


def sides(mean, name):
    """整组取值一起归类。两态里一个是「正常」，另一个就算异常，不管它叫激活、关机还是丢失。"""
    out = {v: side(w, name) for v, w in mean.items()}
    if len(out) == 2 and ('health', 1) in out.values():
        out = {v: s if s == ('health', 1) else ('health', 0) for v, s in out.items()}
    return out


def match_states(src, dst, sname, dname):
    """两态点：返回 {源值: 标准值}；对不出来返回 None。"""
    if not src or not dst:
        return None
    a, b = sides(src, sname), sides(dst, dname)
    # 每个值的数字和意思本来就一样（标准库的取值可以更多），不用换算
    if all(v in dst and (t == dst[v] or (a[v] and a[v] == b[v])) for v, t in src.items()):
        return {v: v for v in src}
    if len(src) != 2 or len(dst) != 2:
        return None
    if set(src.values()) == set(dst.values()):
        back = {t: v for v, t in dst.items()}
        return {v: back[t] for v, t in src.items()}
    if None in a.values() or None in b.values():
        return None
    if len(set(a.values())) != 2 or set(a.values()) != set(b.values()):
        return None
    back = {s: v for v, s in b.items()}
    return {v: back[s] for v, s in a.items()}


def linear(mp):
    """两个源值到两个标准值的直线公式。"""
    if all(s == d for s, d in mp.items()):
        return ''
    (s0, d0), (s1, d1) = sorted(mp.items())
    if (s0, s1) == (d1, d0) and (s0, s1) == (0, 1):
        return '1-x'
    k = Decimal(d1 - d0) / Decimal(s1 - s0)
    ks = num(abs(k))
    body = ('x-%d' % s0 if s0 else 'x') if k > 0 else '%d-x' % s1
    lo = d0 if k > 0 else d1
    exp = body if ks == '1' else '(%s)*%s' % (body, ks)
    return exp + ('+%d' % lo if lo else '')


# ---------- 单位 ----------
UNIT = {}
for dim, table_ in {
    '电压': {'V': 1, 'kV': 1000, 'mV': '0.001'}, '电流': {'A': 1, 'kA': 1000, 'mA': '0.001'},
    '有功': {'W': 1, 'kW': 1000, 'MW': 1000000}, '无功': {'var': 1, 'kvar': 1000, 'Mvar': 1000000},
    '视在': {'VA': 1, 'kVA': 1000, 'MVA': 1000000}, '电度': {'Wh': 1, 'kWh': 1000, 'MWh': 1000000},
    '无功电度': {'varh': 1, 'kvarh': 1000}, '视在电度': {'VAh': 1, 'kVAh': 1000},
    '压力': {'Pa': 1, 'kPa': 1000, 'MPa': 1000000, 'bar': 100000}, '频率': {'Hz': 1}, '时间': {'s': 1, 'min': 60, 'h': 3600},
    '温度': {'℃': 1}, '百分比': {'%': 1}, '长度': {'mm': 1, 'cm': 10, 'm': 1000}, '转速': {'r/min': 1},
    '流量': {'m3/h': 1}, '电阻': {'mΩ': '0.001', 'Ω': 1, 'kΩ': 1000}, '体积': {'L': 1, 'm3': 1000},
}.items():
    for k_, v_ in table_.items():
        UNIT[k_] = (dim, Decimal(v_))
SAME = {'°c': '℃', '°C': '℃', 'C': '℃', '%RH': '%', 'RH%': '%', '%rh': '%', 'rpm': 'r/min', 'RPM': 'r/min', '秒': 's', 'sec': 's', 'S': 's',
        '分': 'min', '分钟': 'min', 'Min': 'min', '时': 'h', '小时': 'h', 'Hour': 'h', 'm³/h': 'm3/h', 'm³': 'm3', '伏': 'V', '安': 'A'}
LOWER = {k.lower(): k for k in UNIT if k not in ('mV', 'mA', 'm', 'mm', 'mΩ')}


def unit(u):
    u = u.strip()
    if u in UNIT:
        return u
    if u in SAME:
        return SAME[u]
    return LOWER.get(u.lower(), u)


def factor(src, dst):
    """源单位换到标准单位乘多少；换不了返回 None。"""
    a, b = unit(src), unit(dst)
    if a == b:
        return Decimal(1)
    if a in UNIT and b in UNIT and UNIT[a][0] == UNIT[b][0]:
        return UNIT[a][1] / UNIT[b][1]
    return None


def num(d):
    s = format(d.normalize(), 'f')
    return s.rstrip('0').rstrip('.') if '.' in s else s


# ---------- 表达式 ----------
BITS = re.compile(r'bits\((x|y),(\d+),(\d+)\)')


def calc(expr, x):
    """按 x 试算；带 bits 的，x 当作取出来的位。写法不对就抛错。"""
    body = expr.split(';')[0]
    body = BITS.sub('x', body)
    if not body:
        return x
    tree = ast.parse(body, mode='eval')
    ok = (ast.Expression, ast.BinOp, ast.UnaryOp, ast.Add, ast.Sub, ast.Mult, ast.Div, ast.USub, ast.Constant, ast.Name, ast.Load)
    for n in ast.walk(tree):
        if not isinstance(n, ok) or (isinstance(n, ast.Name) and n.id != 'x'):
            raise ValueError('看不懂的写法')
    return eval(compile(tree, 'e', 'eval'), {'__builtins__': {}}, {'x': x})


# ---------- 命令 ----------
def cmd_look(a):
    for name, rows in sheets(a.file):
        if a.sheet and name != a.sheet:
            continue
        w = max((len(r) for r in rows), default=0)
        print('\n工作表「%s」 %d 行 %d 列' % (name, len(rows), w))
        for i, r in enumerate(rows[:a.rows], 1):
            print('  第%d行 | %s' % (i, ' | '.join(r)))
        if len(rows) > a.head:
            print('  各列的取值（空的不算）：')
            for j, h in enumerate(rows[a.head - 1]):
                c = Counter(r[j] for r in rows[a.head:] if j < len(r) and r[j])
                show = '；'.join('%s×%d' % (k[:40], v) for k, v in c.most_common(12)) if len(c) <= 30 else '例如 ' + '；'.join(list(c)[:4])
                print('    %s：%d 种  %s' % (h or '第%d列(没有列名)' % (j + 1), len(c), show))


def cmd_layout(a):
    _, rows = table(a.file, a.sheet, a.head)
    need(rows, [a.device, a.addr, a.name] + ([a.port] if a.port else []))
    if a.only:
        rows = [r for r in rows if a.only in r[a.device]]
        if not rows:
            stop('没有设备名里带「%s」的' % a.only)
    dev = OrderedDict()
    for r in rows:
        dev.setdefault((r[a.port] if a.port else '', r[a.device]), []).append(r)
    group = OrderedDict()
    for k, rs in dev.items():
        try:
            base = min(int(r[a.addr], 0) for r in rs)
            sig = tuple((r[a.name], int(r[a.addr], 0) - base) for r in rs)
        except ValueError:
            stop('地址列有不是数字的内容，设备：%s' % k[1])
        group.setdefault(sig, []).append((k, base))
    print('共 %d 台设备、%d 行，点和地址排法分成 %d 种：' % (len(dev), len(rows), len(group)))
    for i, (sig, ks) in enumerate(group.items(), 1):
        ports = OrderedDict()
        for (p, d), b in ks:
            ports.setdefault(p, []).append((d, b))
        big = max(ports, key=lambda p: len(ports[p]))
        first = ports[big][0][1]
        print('\n第%d种：每台 %d 个点，共 %d 台。设备最多的通道%s有 %d 台：' % (i, len(sig), len(ks), '「%s」' % big if a.port else '', len(ports[big])))
        for n, (d, b) in enumerate(ports[big]):
            print('   %s  起始地址 %d  比第一台多 %d  %s' % (tag(n), b, b - first, d))
        diff = OrderedDict()
        for k, _ in ks[1:]:
            for r0, r1 in zip(dev[ks[0][0]], dev[k]):
                for c in r0:
                    if c not in (a.device, a.addr, a.name, a.port, '_行') and r0[c] != r1.get(c, ''):
                        diff.setdefault(c, (k[1], r1[a.name], r0[c], r1.get(c, '')))
        if len(ks) > 1:
            print('   其他列（类型、单位、含义等）每台也都一样' if not diff else '   注意，这些列各台不一样，不能直接复制：')
        for c, (d, n, x, y) in diff.items():
            print('     「%s」例如 %s 的 %s：第一台是「%s」，它是「%s」' % (c, d, n, x, y))
        near = [(sum(x != y for x, y in zip(sig, o)), j, o) for j, o in enumerate(group, 1) if j < i and len(o) == len(sig)]
        if near:
            c, j, o = min(near, key=lambda z: z[0])
            x, y = next((x, y) for x, y in zip(sig, o) if x != y)
            print('   和第%d种只差 %d 个点，例如这里是「%s」(+%d)，那里是「%s」(+%d)' % (j, c, x[0], x[1], y[0], y[1]))


def tag(n):
    return chr(65 + n) if n < 26 else chr(64 + n // 26) + chr(65 + n % 26)


def need(rows, cols):
    if not rows:
        stop('没有数据行')
    miss = [c for c in cols if c and c not in rows[0]]
    if miss:
        stop('表里没有这些列：%s。有：%s' % ('、'.join(miss), '、'.join(k for k in rows[0] if k != '_行')))


def norm(s):
    s = re.sub(r'\{.*?\}|[\s_\-—（）()]', '', s).lower()
    for x, y in (('a相', 'a'), ('b相', 'b'), ('c相', 'c'), ('电能', '电度'), ('报警', '告警'), ('通信', '通讯')):
        s = s.replace(x, y)
    return s


def score(a, b):
    a, b = norm(a), norm(b)
    if not a or not b:
        return 0
    if a == b:
        return 1
    ga, gb = Counter(a), Counter(b)
    one = 2 * sum((ga & gb).values()) / (len(a) + len(b))
    ba, bb = Counter(zip(a, a[1:])), Counter(zip(b, b[1:]))
    two = 2 * sum((ba & bb).values()) / max(1, len(a) + len(b) - 2)
    return 0.99 * (0.6 * one + 0.4 * two)


SYN = [('紧急停机', 'EPO'), ('急停', 'EPO'), ('离线', '通讯丢失'), ('在线点', '通讯故障'), ('兼容', '版本不匹配'), ('零点校准', 'Offset'),
       ('源侧', '电网'), ('整流输入', '主路'), ('相序反', '相序'), ('反序', '相位'), ('缺相', '电压缺相'), ('过载', '负荷过高')]


def candidates(lib, name, u='', n=5, mean=''):
    out = []
    names = [name] + [name.replace(x, y) for x, y in SYN if x in name]
    sm = meanings(mean)
    for p in lib.values():
        s = max(score(k, q) for k in names for q in (p['name'], p['ext']) if q)
        dm = meanings(p['mean'])
        if sm:
            s += 0.4 if sm == dm else 0.1 if dm else -0.3
        elif u and dm:
            s -= 0.3
        if u and p['unit']:
            s += 0.1 if factor(u, p['unit']) is not None else -0.2
        out.append((s, p))
    out.sort(key=lambda t: -t[0])
    return [(s, p) for s, p in out[:n] if s > 0.3]


def show(p):
    return '%s %s%s%s' % (p['id'], p['name'], ' [%s]' % p['unit'] if p['unit'] else '', ' (%s)' % p['mean'] if meanings(p['mean']) else '')


def cmd_find(a):
    if os.path.isdir(a.lib):
        names = sorted(f for f in os.listdir(a.lib) if f.lower().endswith(('.xls', '.xlsx', '.csv')) and not f.startswith('~$'))
        hit = [f for f in names if all(w in f for w in a.words)]
        print('文件夹里共 %d 类设备，名字对得上的 %d 类：' % (len(names), len(hit)))
        for f in hit:
            print('  ' + f)
        return
    lib = load_lib(a.lib)
    if not a.words:
        print('共 %d 个标准点：' % len(lib))
        for p in lib.values():
            print('  ' + show(p))
    for w in a.words:
        print('\n「%s」' % w)
        full = [p for p in lib.values() if w in p['name'] or w in p['ext'] or w == p['id']]
        seen = set()
        for p in full[:30] + [p for _, p in candidates(lib, w, n=8)]:
            if p['id'] not in seen:
                seen.add(p['id'])
                print('  ' + show(p))
        if not seen:
            print('  没有相近的')


def cmd_draft(a):
    _, rows = table(a.file, a.sheet, a.head)
    need(rows, [a.name, a.addr, a.type, a.unit, a.scale, a.meaning, a.writable, a.count, a.bit, a.area])
    for w in a.where or []:
        k, _, v = w.partition('=')
        need(rows, [k])
        rows = [r for r in rows if r[k] == v]
    if not rows:
        stop('按条件筛完一行都没有')
    if not a.bit and len(rows) > 3 and len({r[a.addr] for r in rows}) == 1:
        stop('「%s」这一列全是 %s，多半是从机号，不是寄存器地址，换一列' % (a.addr, rows[0][a.addr]))
    lib = load_lib(a.lib) if a.lib else {}
    out, auto, spare = [], 0, 0
    for r in rows:
        g = lambda c: r[c] if c else ''
        t = g(a.type).lower()
        cnt = g(a.count)
        t = 'int32' if t in ('整数', 'int') and cnt == '2' else 'int16' if t == '整数' else TYPES.get(t, t)
        cand = candidates(lib, r[a.name], g(a.unit), 6, g(a.meaning))
        same = [p for p in lib.values() if norm(p['name']) == norm(r[a.name]) and (not g(a.unit) or not p['unit'] or factor(g(a.unit), p['unit']) is not None)]
        sid = same[0]['id'] if len(same) == 1 else ''
        auto += bool(sid)
        why, how = '', '名字相同' if sid else ''
        if not lib:
            sid, how = 'un', '没有标准库'
        if r[a.name].lower().startswith(SPARE):
            if g(a.meaning):
                how = '待问：名字是%s，但写了取值含义，到底有没有用' % r[a.name]
            else:
                why = '协议标为' + r[a.name]
                spare += 1
        wr = g(a.writable)
        out.append({'拆分标签': '', '点名': r[a.name], '标准ID': sid, '寄存器区': g(a.area) or '保持寄存器', '地址': r[a.addr], '位': g(a.bit), '类型': t,
                    '源单位': g(a.unit), '倍率': g(a.scale) or '1', '源含义': g(a.meaning), '取反': '', '表达式': '',
                    '只读': ('0' if wr in ('1', '是', '可写', 'RW', 'R/W', 'W') else '1') if a.writable else '1',
                    '补充说明': '', '不做原因': why, '依据': how, '候选': ' / '.join(show(p) for _, p in cand)})
    with open(a.out, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.DictWriter(f, LIST)
        w.writeheader()
        w.writerows(out)
    print('已生成 %s：%d 个点，其中备用、预留 %d 个已写好不做原因。' % (a.out, len(out), spare))
    if lib:
        left = sum(not o['标准ID'] and not o['不做原因'] for o in out)
        print('名字完全相同、已填标准ID的 %d 个，也要看一遍；还没定的 %d 个。' % (auto, left))
    else:
        print('没给标准点位库，标准ID全部先填 un。这样出的是草稿，拿到标准库后要重新对。')
    if not a.area:
        print('没指定寄存器区那一列，全部先填「保持寄存器」，这是默认的，要核实。')
    no = [o['点名'] for o, r in zip(out, rows) if not o['不做原因'] and o['类型'] not in ('bit', '') and not o['源含义'] and not (a.scale and r[a.scale])]
    if no:
        print('没写倍率的 %d 个，先按 1 倍，要核实：%s' % (len(no), '、'.join(no[:5]) + ('等' if len(no) > 5 else '')))
    if not a.writable:
        print('没指定可写那一列，全部先填只读，要核实。')
    if any(o['类型'] in ('int16', 'int32') for o in out) and any(r[a.type] == '整数' for r in rows if a.type):
        print('协议只写「整数」，先按有正负号的填，要核实。')
    dup = [k for k, v in Counter(o['标准ID'] for o in out if o['标准ID'] not in ('', 'un')).items() if v > 1]
    if dup:
        print('注意：自动填的标准ID有重复，要核对：' + '、'.join(dup))


def address(raw, area, base):
    raw = raw.strip()
    n = int(raw, 16) if raw.lower().startswith('0x') else int(raw)
    if base == '0':
        return n
    if base == '1':
        return n - 1
    first = {'线圈状态': 1, '离散量输入': 10001, '保持寄存器': 40001, '输入寄存器': 30001}[area]
    if not first <= n <= first + 9998:
        raise ValueError('地址 %s 不在%s的号段里' % (raw, area))
    return n - first


def byte_address(raw, kind, start):
    """PLC 按字节编址：%M256.0、256.0、256。返回 寄存器, 位。偶数字节放 0～7 位。"""
    m = re.fullmatch(r'(?:%?MB?)?(\d+)(?:\.([0-7]))?', raw.strip(), re.I)
    if not m:
        raise ValueError('按字节编址的要写成 %M256.0 或 256 这种')
    first, reg = start
    n = int(m.group(1)) - first
    if n < 0:
        raise ValueError('比起始字节 %d 还小' % first)
    if kind == 'bit':
        if m.group(2) is None:
            raise ValueError('开关量要带位号，如 %M256.0')
        return reg + n // 2, n % 2 * 8 + int(m.group(2))
    if n % 2 or m.group(2) not in (None, '0'):
        raise ValueError('不是从偶数字节开始的，这个点取不了，问 PLC 编程的人')
    return reg + n // 2, None


def cmd_make(a):
    names, src = table(a.list)
    miss = [c for c in LIST[:7] if c not in names]
    if miss:
        stop('点位清单缺列：' + '、'.join(miss))
    byte = a.addr_base == 'byte'
    m = re.fullmatch(r'(\d+):(\d+)', a.plc_start)
    if not m:
        stop('--plc-start 要写成 起始字节:起始寄存器，如 256:0')
    start = int(m.group(1)), int(m.group(2))
    if a.bit_byte_order is None:
        a.bit_byte_order = 'swap' if byte else 'big'
    lib = load_lib(a.lib) if a.lib else {}
    if not lib:
        print('提醒：没给标准点位库，标准ID、单位、取反都没法核对，出的只能算草稿。')
    err, warn, made, skip, asks = [], [], [], [], []
    asking = lambda r: '待问' in r.get('依据', '')
    E = lambda r, m: asking(r) or err.append('第%d行 %s：%s' % (r['_行'], r.get('点名', ''), m))
    W = lambda r, m: asking(r) or warn.append('第%d行 %s：%s' % (r['_行'], r.get('点名', ''), m))
    g = lambda r, k: r.get(k, '')
    un = a.un_start - 1
    un_by_name = {}
    blank = []
    for r in src:
        if g(r, '不做原因'):
            skip.append(r)
            continue
        o = {'r': r, 'tag': g(r, '拆分标签'), 'name': g(r, '点名'), 'unit': '', 'expr': '', 'status': '', 'note': g(r, '补充说明'), 'result': ''}
        (asks if asking(r) else made).append(o)  # 待问的也走一遍，把 un 编号占住，以后补进来不会错位
        if not o['name']:
            E(r, '没有点名')
        area = o['area'] = g(r, '寄存器区')
        if area not in AREAS:
            E(r, '寄存器区要写 %s 之一，现在是「%s」' % ('、'.join(AREAS), area))
            continue
        coil = area in AREAS[:2]
        t = o['type'] = TYPES.get(g(r, '类型').lower(), g(r, '类型').lower())
        if t not in WORDS:
            E(r, '类型「%s」不认识，要写 %s 之一' % (g(r, '类型'), '、'.join(WORDS)))
            continue
        try:
            at = None
            if byte:
                o['addr'], at = byte_address(g(r, '地址'), t, start)
            else:
                o['addr'] = address(g(r, '地址'), area, a.addr_base)
            if not 0 <= o['addr'] <= 65535:
                raise ValueError('换算后是 %d，超出范围，看看 --addr-base 选对没有' % o['addr'])
        except ValueError as e:
            E(r, '地址「%s」不对：%s' % (g(r, '地址'), e))
            continue
        o['bit'] = None
        if byte and coil:
            E(r, '按字节编址的只能放在保持寄存器或输入寄存器里')
        if at is not None:
            o['bit'] = at
            if g(r, '位') not in ('', str(at)):
                E(r, '「位」填了 %s，按地址算是 %d，留空就行' % (g(r, '位'), at))
        elif g(r, '位'):
            if coil:
                E(r, '线圈和离散量输入不用填位')
            elif not g(r, '位').isdigit() or int(g(r, '位')) > 15:
                E(r, '位要写 0～15')
            else:
                o['bit'] = int(g(r, '位'))
                if t != 'bit':
                    E(r, '填了位，类型就要写 bit')
        elif t == 'bit' and not coil:
            E(r, '类型是 bit，要填位号')
        # 标签
        sid = g(r, '标准ID').lower() or ('un' if asking(r) else '')
        std = None
        if sid == 'un':
            if o['name'] in un_by_name and o['tag'] not in un_by_name[o['name']][1]:
                sid = un_by_name[o['name']][0]
                un_by_name[o['name']][1].add(o['tag'])
            else:
                un += 1
                sid = 'un%d' % un
                un_by_name[o['name']] = (sid, {o['tag']})
        elif re.fullmatch(r'un\d+', sid):
            un = max(un, int(sid[2:]))
        elif re.fullmatch(r'\d{4}(\d{3})?', sid):
            std = lib.get(sid[:4])
            if lib and not std:
                E(r, '标准库里没有 %s' % sid[:4])
        elif sid:
            E(r, '标准ID「%s」写法不对，要填 4 位数字，同样的点有几个就加 001、002，库里没有就填 un' % sid)
        elif not asking(r):
            blank.append('%d %s' % (r['_行'], o['name']))
        o['id'] = sid
        o['std'] = std
        # 单位和倍率
        su = g(r, '源单位')
        own = g(r, '表达式')
        try:
            k = Decimal(g(r, '倍率') or '1')
        except InvalidOperation:
            E(r, '倍率「%s」不是数字' % g(r, '倍率'))
            k = Decimal(1)
        if std:
            o['unit'] = std['unit']
            if std['unit'] and re.search(r'功率因数|cos', std['name'], re.I):
                W(r, '标准库给「%s」写的单位是 %s，功率因数本来没有单位，可能是标准库写错，要问平台方' % (std['name'], std['unit']))
            if su and std['unit']:
                f = factor(su, std['unit'])
                if f is None and not own:
                    E(r, '源单位 %s 换不到标准单位 %s。先看标准ID对不对，对的话在「表达式」里自己写换算' % (su, std['unit']))
                k *= f or 1
            elif std['unit'] and not su and not own:
                W(r, '协议没写单位，按标准单位 %s 当作一致' % std['unit'])
            elif su and not std['unit']:
                o['unit'] = su if su in UNIT or su in SAME else LOWER.get(su.lower(), su)
                W(r, '标准库没写单位，先用协议的 %s' % o['unit'])
        else:
            o['unit'] = su if su in UNIT or su in SAME else LOWER.get(su.lower(), su)
            if not su and not meanings(g(r, '源含义')) and t != 'bit' and not coil:
                W(r, '协议没写单位，也没写取值含义')
        # 含义
        sm = meanings(g(r, '源含义'))
        dm = meanings(std['mean']) if std else OrderedDict()
        inv = g(r, '取反')
        if inv not in ('', '是', '否'):
            E(r, '取反只能写 是、否 或留空')
        base = ''
        if own:
            base = own
        elif std and dm:
            mp = match_states(sm, dm, o['name'], std['name'])
            if inv:
                base = '1-x' if inv == '是' else ''
                if inv == '是' and set(sm) - {0, 1}:
                    E(r, '源值不是 0 和 1，不能用取反，在「表达式」里写换算')
            elif mp:
                base = linear(mp)
            elif not sm:
                E(r, '标准点是 %s，协议没写每个值的意思。查清后填「源含义」，或者确认后填「取反」' % std['mean'])
            elif len(sm) == 2 and len(dm) == 2:
                E(r, '判断不了要不要取反：协议 %s，标准 %s。看懂后在「取反」填 是 或 否' % (g(r, '源含义'), std['mean']))
            elif sm != dm:
                E(r, '取值对不上：协议 %s，标准 %s。改用别的标准点，或在「表达式」里写换算，或填 un' % (g(r, '源含义'), std['mean']))
        elif inv == '是':
            base = '1-x'
        if not own and k != 1:
            if base:
                E(r, '状态点不该有倍率 %s' % num(k))
            else:
                base = 'x*' + num(k)
        o['base'] = base
        # 复核：真的把每个源值代进去算一遍
        if std and dm and sm and not any(m.startswith('第%d行 ' % r['_行']) for m in err):
            res = []
            sa, da = sides(sm, o['name']), sides(dm, std['name'])
            for v, word in sm.items():
                try:
                    y = calc(base, v)
                except Exception:
                    if own:
                        W(r, '自己写的表达式没法试算，要人工核对：' + own)
                        break
                    raise
                to = dm.get(int(y)) if y == int(y) else None
                res.append('%s=%s → %s=%s' % (v, word, num(Decimal(str(y))), to or '标准里没有'))
                p, q = sa[v], da.get(int(y)) if to else None
                if to is None:
                    W(r, '源值 %s(%s) 算出来是 %s，标准里没有这个值' % (v, word, num(Decimal(str(y)))))
                elif p and q and p[0] == q[0] and p[1] != q[1]:
                    E(r, '意思反了：%s，换算后成了「%s」' % (word, to))
            o['result'] = '；'.join(res)
        # 描述和说明
        many = std['mean'] if std and len(dm) > 2 else ';'.join('%d=%s' % kv for kv in sm.items()) if not std and len(sm) > 2 else ''
        o['desc'] = half(o['name'] + ('(%s)' % many.replace('\n', ' ') if many else ''))
        if a.note == 'meaning' and not o['note']:
            o['note'] = ';'.join('%d=%s' % kv for kv in (dm or sm).items())
        o['note'] = half(o['note'])
        if g(r, '只读') not in ('0', '1', ''):
            E(r, '只读要写 1 或 0')
        o['ro'] = g(r, '只读') or '1'
        o['status'] = '标准点' if std else '自定义' if sid.startswith('un') else '没核对'
    if blank:
        err.append('还有 %d 个点没定标准ID（行号 点名）：%s' % (len(blank), '；'.join(blank)))
    if err:
        report_problems(err, warn)
        stop('有 %d 处要改，没有出文件。' % len(err))
    if not made:
        stop('没有要做的点，待问 %d 个，不做 %d 个' % (len(asks), len(skip)))
    nums = [text(g(o['r'], '地址')) for o in made]
    if a.addr_base != '4x' and all(re.fullmatch(r'[34]\d{4}', n) for n in nums):
        warn.insert(0, '地址全是 %s 这种五位数，多半该用 --addr-base 4x，现在选的是 %s，先核对' % (nums[0], a.addr_base))
    # 复制到同布局的其他设备
    tags = list(OrderedDict.fromkeys(o['tag'] for o in made))
    if a.copy:
        if len(tags) != 1:
            stop('--copy 只能用在只有一个拆分标签的清单上，现在有：' + '、'.join(tags))
        first = tags[0] or 'A'
        for o in made:
            o['tag'] = first
        base_rows = list(made)
        for c in a.copy:
            m = re.fullmatch(r'([A-Z]{1,4}):(\d+)', c)
            if not m or m.group(1) == first:
                stop('--copy 要写成 B:300，意思是第二台标签 B，地址比第一台多 300。标签不能和第一台重复')
            for o in base_rows:
                n = dict(o)
                n['tag'], n['addr'] = m.group(1), o['addr'] + int(m.group(2))
                made.append(n)
        tags = list(OrderedDict.fromkeys(o['tag'] for o in made))
    if a.device:
        dev = dict(d.split('=', 1) for d in a.device if '=' in d)
        for o in made:
            if o['tag'] not in dev:
                stop('--device 没写拆分标签「%s」是哪台设备' % o['tag'])
            o['note'] = half(dev[o['tag']])
    if len(tags) > 1 and '' in tags:
        stop('有的点写了拆分标签，有的没写，要统一')
    # 位表达式、出行
    head, out = {}, []
    for o in made:
        e = o['base']
        if o['bit'] is not None:
            key = (o['tag'], o['area'], o['addr'])
            v, tail = ('x', '') if key not in head else ('y', ';' + head[key])
            head.setdefault(key, o['id'])
            b = 'bits(%s,%d,%d)' % (v, o['bit'], o['bit'] + 1)
            if e in ('', '1-x'):
                e = (b if not e else '1-(%s)' % b) + tail
            elif 'bits(' not in e:
                stop('第%d行 %s：按位取的点，表达式只支持取反' % (o['r']['_行'], o['name']))
        o['expr'] = e
        swap_b = a.bit_byte_order == 'big' if o['bit'] is not None else a.order in ('big', 'word-swap')
        swap_r = WORDS[o['type']] > 1 and a.order in ('word-swap', 'all-swap')
        ad = OrderedDict([('address', '0x%04X' % o['addr'])])
        if o['bit'] is not None:
            ad['bit'] = o['bit']
        ad['registerType'] = o['area']
        if a.style == 'isSwap':
            ad['isSwapBytes'], ad['isSwapRegisters'] = int(swap_b), int(swap_r)
        else:
            ad['swapBytes'], ad['swapRegisters'] = swap_b, swap_r
        out.append([o['id'], json.dumps(ad, ensure_ascii=False, separators=(',', ':')), o['ro'], o['type'], o['unit'], o['desc'], '', e, '', '',
                    o['note'], o['tag'], '1'])
    e2, w2 = inspect(out, lib)
    if e2:
        report_problems(e2, warn + w2)
        stop('查出 %d 处问题，没有出文件。' % len(e2))
    if os.path.exists(a.out):
        stop('文件已经有了，不覆盖，换个名字：' + a.out)
    if not a.out.lower().endswith('.xls'):
        stop('输出文件名要以 .xls 结尾')
    write_xls(a.out, out)
    rep = a.out[:-4] + '-核对.xlsx'
    write_report(rep, made, skip, asks, warn + w2)
    # 读回来再查一遍，确认写进去的和要写的一样
    back = sheets(a.out)
    if back[0][1][1:] != [[text(c) for c in r] for r in out]:
        stop('文件写完读回来不一样，别用这个文件：' + a.out)
    c = Counter(o['status'] for o in made)
    report_problems([], warn + w2)
    print('\n做好了：%s' % a.out)
    print('清单 %d 行 = 做 %d + 待问 %d + 不做 %d；%s点表 %d 行，拆分标签：%s' % (len(src), len(src) - len(skip) - len(asks), len(asks), len(skip), '复制到同布局设备后，' if a.copy else '', len(out),
                                                       '、'.join(t or '空' for t in tags)))
    print('其中 ' + '，'.join('%s %d' % kv for kv in c.items()))
    guess = sum('推断' in g(o['r'], '依据') for o in made)
    if guess:
        print('依据是推断的 %d 行，核对表里涂了蓝色，要请懂的人看。' % guess)
    if asks:
        print('待问的 %d 个没放进点表，在核对表「待问」里。问清后改掉「依据」里的待问，换个文件名再出一次。' % len(asks))
    print('寄存器区：%s；协议没写明的话要核实。' % '，'.join('%s %d' % kv for kv in Counter(o['area'] for o in made).items()))
    print('大小端：%s；协议没写明的话，要拿一个现场已知的数核对。' % {'big': '大端', 'word-swap': '两个寄存器对调', 'byte-swap': '高低字节对调', 'all-swap': '全反'}[a.order])
    print('核对表：%s' % rep)


def half(s):
    for x, y in zip('，；：（）＝［］｛｝＋－＊／', ',;:()=[]{}+-*/'):
        s = s.replace(x, y)
    return s.replace('“', '"').replace('”', '"').replace('‘', "'").replace('’', "'")


def report_problems(err, warn):
    if err:
        print('\n要改的 %d 处：' % len(err))
        for m in err:
            print('  ✗ ' + m)
    if warn:
        print('\n要看一眼的 %d 处：' % len(warn))
        for m in warn[:60]:
            print('  ! ' + m)
        if len(warn) > 60:
            print('  ……还有 %d 处，见核对表' % (len(warn) - 60))


def inspect(rows, lib):
    """查成品行。rows 不含表头。"""
    err, warn = [], []
    ids, adr, heads, spans = {}, {}, {}, {}
    for i, r in enumerate(rows, 2):
        r = [text(c) for c in r] + [''] * (13 - len(r))
        p = '点表第%d行 %s：' % (i, r[5])
        E, W = (lambda m: err.append(p + m)), (lambda m: warn.append(p + m))
        sid, tg, expr = r[0], r[11], r[7]
        if not re.fullmatch(r'\d{4}(\d{3})?|un\d+', sid):
            W('点位标签「%s」不是常见写法' % sid) if sid else E('点位标签空着')
        if (tg, sid) in ids:
            E('拆分标签「%s」里点位标签 %s 重复，前一个在第%d行' % (tg, sid, ids[tg, sid]))
        ids.setdefault((tg, sid), i)
        if r[2] not in ('0', '1'):
            E('是否只读要写 0 或 1')
        if r[3] not in WORDS:
            E('数据类型「%s」不对' % r[3])
        if r[12] != '1':
            E('是否有效要写 1')
        for n in range(13):
            bad = [c for c in r[n] if c in FULL]
            if bad:
                (W if n in (5, 10) else E)('「%s」里有中文标点 %s' % (COLS[n].strip('*'), ' '.join(sorted(set(bad)))))
        try:
            ad = json.loads(r[1])
            n = int(ad['address'], 16)
        except Exception:
            E('点位地址格式不对：' + r[1])
            continue
        if ad.get('registerType') not in AREAS:
            E('寄存器区不对：%s' % ad.get('registerType'))
        if not (('swapBytes' in ad and 'swapRegisters' in ad) or ('isSwapBytes' in ad and 'isSwapRegisters' in ad)):
            E('点位地址缺大小端开关')
        b = ad.get('bit')
        key = (tg, ad.get('registerType'), n)
        if key + (b,) in adr:
            E('和第%d行读的是同一个地址%s' % (adr[key + (b,)], '同一位' if b is not None else ''))
        adr.setdefault(key + (b,), i)
        if r[3] in WORDS and r[3] != 'bit':
            for q in range(n, n + WORDS[r[3]]):
                k2 = (tg, ad.get('registerType'), q)
                if k2 in spans and spans[k2][1] != n:
                    W('占的寄存器和第%d行有重叠，查地址或类型' % spans[k2][0])
                    break
                spans.setdefault(k2, (i, n))
        m = BITS.search(expr)
        if b is not None:
            if ad.get('registerType') in AREAS[:2]:
                E('线圈和离散量输入不写 bit')
            if not m or int(m.group(2)) != b:
                E('地址里的位是 %s，表达式是「%s」，对不上' % (b, expr))
            elif m.group(1) == 'x':
                if key in heads:
                    E('同一个寄存器已经有首点（第%d行），这里要写 y' % heads[key][0])
                heads.setdefault(key, (i, sid))
            else:
                ref = expr.split(';')[1] if ';' in expr else ''
                if key not in heads or heads[key][1] != ref:
                    E('首点标签「%s」不是同一个寄存器的第一个点' % ref)
        elif m and m.group(1) == 'x':
            heads.setdefault(key, (i, sid))
        if '1-bits(' in expr:
            E('取反少括号，要写 1-(bits(...))')
        if expr:
            try:
                calc(expr, 1)
            except Exception:
                W('表达式没法试算，人工看一下：' + expr)
        if lib and re.fullmatch(r'\d{4}(\d{3})?', sid):
            std = lib.get(sid[:4])
            if not std:
                E('标准库里没有 %s' % sid[:4])
            elif std['unit'] and r[4] != std['unit']:
                W('单位是「%s」，标准是「%s」' % (r[4], std['unit']))
    return err, warn


def cmd_check(a):
    all_ = sheets(a.file)
    name, rows = all_[0]
    print('工作表：%s；%d 个点' % ('、'.join(s[0] for s in all_), len(rows) - 1))
    if not rows or rows[0][:13] != COLS:
        stop('表头和 13 列标准不一样：%s' % (rows[0] if rows else '空表'))
    err, warn = inspect(rows[1:], load_lib(a.lib) if a.lib else {})
    if len(all_) > 1 or name != '点位':
        warn.insert(0, '工作表应该只有一个，名字叫「点位」')
    for f in a.other or []:
        r2 = sheets(f)[0][1]
        if not r2 or r2[0][:13] != COLS:
            stop('表头和 13 列标准不一样：' + f)
        same = sorted({text(r[0]) for r in rows[1:]} & {text(r[0]) for r in r2[1:]})
        if same:
            warn.append('和 %s 有 %d 个点位标签重复，绑到同一台设备会互相覆盖：%s' % (os.path.basename(f), len(same), '、'.join(same[:20])))
        else:
            print('和 %s 没有重复的点位标签' % os.path.basename(f))
    report_problems(err, warn)
    print('\n结论：%d 处错误，%d 处要看一眼。%s' % (len(err), len(warn), '' if a.lib else '没给标准库，标签和单位没核对。'))
    print('check 只看点表本身，看不到协议，含义和倍率对不对以出表时的核对表为准。')
    sys.exit(1 if err else 0)


def write_xls(path, rows):
    import xlwt
    if len(rows) > 65000:
        stop('点太多，一张 xls 放不下，要分成几张')
    wb = xlwt.Workbook(encoding='utf-8')
    ws = wb.add_sheet('点位')
    for i, r in enumerate([COLS] + rows):
        for j, c in enumerate(r):
            ws.write(i, j, c)
    wb.save(path)


def write_report(path, made, skip, asks, warn):
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '逐点核对'
    ws.append(['拆分标签', '协议点名', '协议地址', '点表地址', '点位标签', '标准点名', '点表单位', '协议单位', '倍率', '协议含义', '表达式', '每个值换算后', '属于', '依据'])
    for o in made:
        r, s = o['r'], o['std']
        ws.append([o['tag'], o['name'], r.get('地址', '') if o['tag'] == made[0]['tag'] else '', '0x%04X%s' % (o['addr'], '' if o['bit'] is None else ' 第%d位' % o['bit']), o['id'], s['name'] if s else '', o['unit'], r.get('源单位', ''), r.get('倍率', ''), r.get('源含义', ''), o['expr'], o['result'], o['status'], r.get('依据', '')])
        if '推断' in r.get('依据', ''):
            for c in ws[ws.max_row]:
                c.fill = PatternFill('solid', fgColor='BDD7EE')
        elif o['status'] != '标准点':
            for c in ws[ws.max_row]:
                c.fill = PatternFill('solid', fgColor='FFF2CC' if o['status'] == '自定义' else 'F8CBAD')
    s2 = wb.create_sheet('没做的点')
    s2.append(['协议点名', '地址', '原因'])
    for r in skip:
        s2.append([r.get('点名', ''), r.get('地址', ''), r['不做原因']])
    s4 = wb.create_sheet('待问')
    s4.append(['协议点名', '地址', '要问什么'])
    for o in asks:
        s4.append([o['name'], o['r'].get('地址', ''), o['r'].get('依据', '')])
    s3 = wb.create_sheet('要看一眼')
    s3.append(['内容'])
    for m in warn:
        s3.append([m])
    for s in wb.worksheets:
        s.freeze_panes = 'A2'
        for c in s[1]:
            c.font = Font(bold=True)
        for col in s.columns:
            s.column_dimensions[col[0].column_letter].width = min(50, max(10, 2 * max(len(str(c.value or '')) for c in col[:200])))
    wb.save(path)


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    s = p.add_subparsers(dest='cmd', required=True)
    q = s.add_parser('look')
    q.add_argument('file'); q.add_argument('--sheet'); q.add_argument('--rows', type=int, default=8); q.add_argument('--head', type=int, default=1, help='列名在第几行')
    q = s.add_parser('layout')
    q.add_argument('file'); q.add_argument('--sheet'); q.add_argument('--head', type=int, default=1)
    for c in ('device', 'addr', 'name'):
        q.add_argument('--' + c, required=True, help='对应的列名')
    q.add_argument('--port', help='端口号那一列的列名'); q.add_argument('--only', help='只看设备名里带这几个字的')
    q = s.add_parser('find')
    q.add_argument('lib', help='一个标准库文件，或放标准库的文件夹'); q.add_argument('words', nargs='*')
    q = s.add_parser('draft')
    q.add_argument('file'); q.add_argument('--sheet'); q.add_argument('--head', type=int, default=1)
    q.add_argument('--name', required=True); q.add_argument('--addr', required=True)
    for c in ('type', 'unit', 'scale', 'meaning', 'writable', 'count', 'bit', 'area'):
        q.add_argument('--' + c, help='对应的列名')
    q.add_argument('--where', action='append', help='只取某些行，写成 列名=值，可以写多个')
    q.add_argument('--lib'); q.add_argument('--out', required=True)
    q = s.add_parser('make')
    q.add_argument('list'); q.add_argument('--lib'); q.add_argument('--out', required=True)
    q.add_argument('--addr-base', choices=['0', '1', '4x', 'byte'], required=True, help='协议地址从 0 起、从 1 起、40001 这种写法，还是 PLC 按字节编址（%%M256.0）')
    q.add_argument('--plc-start', default='0:0', help='按字节编址时，起始字节:起始寄存器')
    q.add_argument('--order', choices=['big', 'word-swap', 'byte-swap', 'all-swap'], default='big', help='数值点的大小端')
    q.add_argument('--bit-byte-order', choices=['big', 'swap'], help='位点的高低字节，按字节编址时默认 swap，其余默认 big')
    q.add_argument('--copy', nargs='*', help='同布局的其他设备，写成 B:300 C:600')
    q.add_argument('--device', nargs='*', help='补充说明写设备代号，写成 A=设备1 B=设备2')
    q.add_argument('--note', choices=['none', 'meaning'], default='none', help='补充说明空着，还是写取值含义')
    q.add_argument('--style', choices=['swap', 'isSwap'], default='swap', help='大小端开关的字段名')
    q.add_argument('--un-start', type=int, default=1)
    q = s.add_parser('check')
    q.add_argument('file'); q.add_argument('--lib')
    q.add_argument('--with', dest='other', nargs='*', help='绑到同一台设备的其他点表，查标签有没有重复')
    a = p.parse_args()
    try:
        {'look': cmd_look, 'layout': cmd_layout, 'find': cmd_find, 'draft': cmd_draft, 'make': cmd_make, 'check': cmd_check}[a.cmd](a)
    except ImportError as e:
        stop('缺少组件 %s，先运行：python -m pip install xlrd xlwt openpyxl' % e.name)
    except PermissionError as e:
        stop('文件打不开，多半是正在被 Excel 或 WPS 打开，关掉再试：%s' % e.filename)


if __name__ == '__main__':
    main()
