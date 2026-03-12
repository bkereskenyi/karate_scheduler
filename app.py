import streamlit as st
import pandas as pd
import numpy as np
import re
import math
import io
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────────────────────────────────────
# PAGE CONFIG
# ─────────────────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Karate Verseny Ütemező",
    page_icon="🥋",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─────────────────────────────────────────────────────────────────────────────
# CUSTOM CSS
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=DM+Mono:wght@400;500&display=swap');

html, body, [class*="css"] {
    font-family: 'Syne', sans-serif;
}

.main { background: #0d0f14; }

[data-testid="stSidebar"] {
    background: #13161d;
    border-right: 1px solid #2a2d36;
}

h1, h2, h3 { font-family: 'Syne', sans-serif; font-weight: 800; }

.hero-title {
    font-family: 'Syne', sans-serif;
    font-weight: 800;
    font-size: 2.6rem;
    letter-spacing: -1px;
    background: linear-gradient(135deg, #f5a623 0%, #e05c2a 50%, #c0392b 100%);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    background-clip: text;
    line-height: 1.1;
    margin-bottom: 0.2rem;
}

.hero-sub {
    font-family: 'DM Mono', monospace;
    font-size: 0.8rem;
    color: #5a5f6e;
    letter-spacing: 2px;
    text-transform: uppercase;
    margin-bottom: 2rem;
}

.stat-card {
    background: #181b24;
    border: 1px solid #2a2d36;
    border-radius: 10px;
    padding: 1.1rem 1.3rem;
    margin-bottom: 0.7rem;
}

.stat-value {
    font-family: 'Syne', sans-serif;
    font-weight: 800;
    font-size: 2rem;
    color: #f5a623;
    line-height: 1;
}

.stat-label {
    font-family: 'DM Mono', monospace;
    font-size: 0.72rem;
    color: #5a5f6e;
    text-transform: uppercase;
    letter-spacing: 1.5px;
    margin-top: 0.25rem;
}

.section-header {
    font-family: 'Syne', sans-serif;
    font-weight: 700;
    font-size: 1rem;
    color: #e8eaf0;
    text-transform: uppercase;
    letter-spacing: 2px;
    border-bottom: 2px solid #f5a623;
    padding-bottom: 0.4rem;
    margin: 1.5rem 0 1rem 0;
}

.badge-kata {
    background: #1a3a2a;
    color: #4caf7d;
    border: 1px solid #2d6644;
    padding: 2px 8px;
    border-radius: 4px;
    font-family: 'DM Mono', monospace;
    font-size: 0.72rem;
}

.badge-kumite {
    background: #3a1a0a;
    color: #f5a623;
    border: 1px solid #6b3310;
    padding: 2px 8px;
    border-radius: 4px;
    font-family: 'DM Mono', monospace;
    font-size: 0.72rem;
}

.warning-box {
    background: #2a1a0a;
    border: 1px solid #f5a623;
    border-left: 4px solid #f5a623;
    border-radius: 6px;
    padding: 0.8rem 1rem;
    margin: 0.5rem 0;
    font-size: 0.88rem;
    color: #e8d5b0;
}

.skip-box {
    background: #1a1a2a;
    border: 1px solid #4a4a6a;
    border-left: 4px solid #7070c0;
    border-radius: 6px;
    padding: 0.8rem 1rem;
    margin: 0.5rem 0;
    font-size: 0.85rem;
    color: #b0b0d0;
}

.tatami-bar-wrap {
    background: #181b24;
    border: 1px solid #2a2d36;
    border-radius: 8px;
    padding: 0.8rem 1rem;
    margin-bottom: 0.5rem;
}

.tatami-label {
    font-family: 'DM Mono', monospace;
    font-size: 0.78rem;
    color: #8a8fa0;
    margin-bottom: 0.3rem;
}

.end-time-big {
    font-family: 'Syne', sans-serif;
    font-weight: 800;
    font-size: 3rem;
    color: #f5a623;
    letter-spacing: -1px;
}

.stDataFrame { border-radius: 8px; overflow: hidden; }

div[data-testid="stNumberInput"] label,
div[data-testid="stTimeInput"] label,
div[data-testid="stSelectbox"] label,
div[data-testid="stSlider"] label {
    font-family: 'DM Mono', monospace;
    font-size: 0.78rem;
    color: #8a8fa0;
    text-transform: uppercase;
    letter-spacing: 1.2px;
}

.stButton button {
    background: linear-gradient(135deg, #f5a623, #e05c2a);
    color: white;
    font-family: 'Syne', sans-serif;
    font-weight: 700;
    border: none;
    border-radius: 8px;
    padding: 0.6rem 2rem;
    font-size: 0.95rem;
    letter-spacing: 0.5px;
    transition: opacity 0.2s;
}
.stButton button:hover { opacity: 0.85; }

.step-pill {
    display: inline-block;
    background: #f5a623;
    color: #0d0f14;
    font-family: 'Syne', sans-serif;
    font-weight: 800;
    font-size: 0.75rem;
    padding: 2px 9px;
    border-radius: 20px;
    margin-right: 8px;
    vertical-align: middle;
}
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# TIMING RULES ENGINE
# ─────────────────────────────────────────────────────────────────────────────
KATA_IND = {
    1:(5,8,10),2:(5,6,8),3:(5,6,8),4:(7,8,11),5:(12,14,19),
    6:(17,20,27),7:(21,24,33),8:(25,28,39),9:(27,30,42),
    10:(29,32,45),11:(29,32,45),12:(33,36,51),13:(39,42,60),
    14:(41,44,63),15:(43,46,66),16:(45,48,69),
}
KATA_TEAM = {1:8,2:8,3:20,4:25,5:40,6:50,7:65,8:70,9:70,10:85,11:100,12:110}
KUMITE_TBL = {
    3:(20,15,15),4:(35,25,30),5:(60,40,50),6:(55,40,45),
    7:(55,40,45),8:(70,45,55),9:(None,50,60),
    13:(None,65,None),15:(75,75,90),17:(80,80,None),18:(85,85,None),
}
KUMITE_MC = {1:0,2:1,3:3,4:6,5:10,6:9,7:9,8:11,9:12,
             10:13,11:13,12:15,13:16,14:17,15:18,16:19,17:20,18:21}

def kata_level(name):
    s = str(name).strip()
    if 'TEAM' in s.upper(): return 'TEAM'
    if s.startswith('A,'): return 'A'
    if s.startswith('B,'): return 'B'
    return 'C'

def estimate_kata(n, name, rules):
    level = kata_level(name)
    b_floor    = rules.get('b_kata_floor', 35)
    a_floor    = rules.get('a_kata_floor', 20)
    c_rate_big = rules.get('c_kata_rate_big', 3.3)

    if level == 'TEAM':
        return KATA_TEAM.get(n, 110 + (n-12)*10)

    col = {'C':0,'B':1,'A':2}[level]
    if n <= 16:
        v = KATA_IND[n][col]
        if level == 'B': return max(v, b_floor)
        if level == 'A': return max(v, a_floor)
        return v

    # Large C groups: use configurable rate
    if level == 'C':
        base = KATA_IND[16][col]
        return round(base + (n - 16) * c_rate_big)
    rates = {'B':2.3,'A':3.3}
    base = KATA_IND[16][col]
    v = round(base + (n-16)*rates[level])
    if level == 'B': return max(v, b_floor)
    if level == 'A': return max(v, a_floor)
    return v

def kumite_age_cat(name):
    s = str(name)
    level = 'B' if s.startswith('B,') else ('A' if s.startswith('A,') else 'C')
    is_beg = any(x in s.lower() for x in ['kyu','technik','szivacs'])
    if s.strip().endswith(' 5') or re.search(r'\b5\b', s): return 'young_1min'
    if '6-7'  in s: return 'young_1min'
    if '8-9'  in s: return 'young_1min'
    if '10-11' in s: return 'young_1min' if (level=='C' or is_beg) else 'young_15min'
    if '12-13' in s: return 'young_1min' if (level=='C' or is_beg) else 'young_15min'
    if '14-15' in s: return 'kadet'
    if '16-17' in s: return 'junior'
    return 'adult'

def estimate_kumite(n, name, rules):
    if n <= 0: return 0
    min_floor = rules.get('kumite_min_floor', 15)
    if n == 1: return min_floor
    age_cat = kumite_age_cat(name)
    if age_cat in ('kadet','junior','adult'):
        col = {'adult':0,'kadet':1,'junior':2}[age_cat]
        if n in KUMITE_TBL and KUMITE_TBL[n][col] is not None:
            return max(KUMITE_TBL[n][col], min_floor)
        mc = KUMITE_MC.get(n, 21+(n-18))
        v = max(5, round(mc*{'kadet':5.0,'junior':5.5,'adult':6.0}[age_cat]))
        return max(v, min_floor)
    mc = KUMITE_MC.get(n, 21+(n-18))
    v = max(5, round(mc*(3.5 if age_cat=='young_1min' else 4.0)))
    return max(v, min_floor)

AGE_MAP = {'4-5':'05','6-7':'06-07','8-9':'08-09','10-11':'10-11',
           '12-13':'12-13','14-15':'14-15','16-17':'16-17','18-20':'18-20'}

def get_age(name):
    s = str(name)
    if 'technik' in s.lower():
        for k,v in AGE_MAP.items():
            if k in s: return v
    for k,v in AGE_MAP.items():
        if k in s: return v
    if s.strip().endswith(' 5') or re.search(r'\b5\b', s): return '05'
    if 'FELN' in s.upper(): return 'FELNŐTT'
    if '35' in s: return '35+'
    return 'EGYÉB'

def get_disc(name):
    return 'kumite' if any(x in str(name).lower() for x in ['kumite','szivacs']) else 'kata'

# ─────────────────────────────────────────────────────────────────────────────
# LOAD & ESTIMATE
# ─────────────────────────────────────────────────────────────────────────────
COL_GROUPS = [
    ('FIÚ / FÉRFI KATA',   'EDDIG NEVEZETTEK SZÁMA',   'kata',   'Fiú'),
    ('FIÚ / FÉRFI KUMITE', 'EDDIG NEVEZETTEK SZÁMA.1', 'kumite', 'Fiú'),
    ('LÁNY / NŐI KATA',    'EDDIG NEVEZETTEK SZÁMA.2', 'kata',   'Lány'),
    ('LÁNY / NŐI KUMITE',  'EDDIG NEVEZETTEK SZÁMA.3', 'kumite', 'Lány'),
]

def load_events(df, rules):
    events = []
    for nc, cc, disc, gender in COL_GROUPS:
        for _, row in df.iterrows():
            n, c = row.get(nc), row.get(cc)
            if not (pd.notna(n) and pd.notna(c) and float(c) > 0): continue
            name  = str(n).strip()
            count = int(float(c))
            if disc == 'kata':
                dur = estimate_kata(count, name, rules)
            else:
                dur = estimate_kumite(count, name, rules)
            events.append({
                'name': name, 'count': count, 'duration': dur,
                'age_group': get_age(name), 'discipline': disc, 'gender': gender,
            })
    return events

# ─────────────────────────────────────────────────────────────────────────────
# SCHEDULER
# ─────────────────────────────────────────────────────────────────────────────
AGE_ORDER = ['05','06-07','08-09','10-11','12-13','14-15','16-17','18-20','FELNŐTT','35+','EGYÉB']

def m2t(m):
    t = 9*60 + m
    return f"{t//60:02d}:{t%60:02d}"

def split_events(events, split_max, use_rate=True):
    result = []
    for e in events:
        n = e['count']
        if n <= split_max:
            result.append({**e, 'parent_name': e['name'], 'bracket': 0, 'num_brackets': 1})
            continue
        num_b   = math.ceil(n / split_max)
        base_n  = n // num_b
        leftover = n % num_b
        rate    = e['duration'] / n if use_rate else None
        for i in range(num_b):
            bn = base_n + (1 if i < leftover else 0)
            bd = max(10, round(rate * bn)) if rate else e['duration']
            label = f"{i+1}. csoport"
            result.append({**e,
                'name': f"{e['name']} ({label})",
                'count': bn, 'duration': bd,
                'parent_name': e['name'], 'bracket': i, 'num_brackets': num_b,
            })
    return result

def run_scheduler(events, num_tatami, break_start, break_end, buffer):
    tat_end = [0] * num_tatami

    def find_slot(dur, min_start=0, avoid=None):
        best_ti, best_s = -1, float('inf')
        for i in range(num_tatami):
            if avoid and i in avoid: continue
            buf  = buffer if tat_end[i] > 0 else 0
            free = max(tat_end[i] + buf, min_start)
            if break_start <= free < break_end:     free = break_end
            if free < break_start and free+dur > break_start: free = break_end
            if free < best_s: best_s, best_ti = free, i
        if best_ti == -1:
            return find_slot(dur, min_start, avoid=None)
        tat_end[best_ti] = best_s + dur
        return best_ti, best_s, best_s + dur

    def sched_parallel(brackets, min_start=0):
        used = []
        for b in brackets:
            ti, s, en = find_slot(b['duration'], min_start, avoid={t for t,_,_ in used})
            used.append((ti, s, en))
        return used

    by_age = defaultdict(lambda: {'kata': [], 'kumite': []})
    for e in events:
        by_age[e['age_group']][e['discipline']].append(e)

    scheduled = []
    kata_ends = {}

    for ag in AGE_ORDER:
        if ag not in by_age: continue
        evts = by_age[ag]['kata']
        by_parent = defaultdict(list)
        for e in evts: by_parent[e['parent_name']].append(e)
        ends = []
        for pname, brackets in sorted(by_parent.items(), key=lambda x: -x[1][0]['duration']):
            slots = sched_parallel(brackets)
            for e, (ti, s, en) in zip(brackets, slots):
                scheduled.append({**e, 'tatami': ti+1, 'start': s, 'end': en})
                ends.append(en)
        kata_ends[ag] = max(ends) if ends else (max(tat_end) if any(t>0 for t in tat_end) else 0)

    for ag in AGE_ORDER:
        if ag not in by_age: continue
        evts = by_age[ag]['kumite']
        by_parent = defaultdict(list)
        for e in evts: by_parent[e['parent_name']].append(e)
        kpe = kata_ends.get(ag, 0)
        for pname, brackets in sorted(by_parent.items(), key=lambda x: -x[1][0]['duration']):
            slots = sched_parallel(brackets, min_start=kpe)
            for e, (ti, s, en) in zip(brackets, slots):
                scheduled.append({**e, 'tatami': ti+1, 'start': s, 'end': en})

    scheduled.sort(key=lambda x: (x['start'], x['tatami']))
    return scheduled

# ─────────────────────────────────────────────────────────────────────────────
# EXCEL EXPORT
# ─────────────────────────────────────────────────────────────────────────────
KATA_CLR = {'05':'FFF2CC','06-07':'FFE8A1','08-09':'F4C842','10-11':'C6EFCE',
            '12-13':'9DC3E6','14-15':'BDD7EE','16-17':'D9B3FF','18-20':'F4B8D1',
            'FELNŐTT':'FFD7A8','35+':'FFBF86','EGYÉB':'E2E2E2'}
KUMI_CLR = {'05':'FFD966','06-07':'F5A623','08-09':'C87A10','10-11':'70AD47',
            '12-13':'2E75B6','14-15':'1A5494','16-17':'7030A0','18-20':'C0366A',
            'FELNŐTT':'ED7D31','35+':'B8461B','EGYÉB':'BFBFBF'}
FONT_CLR = {'05':'000000','06-07':'000000','08-09':'000000','10-11':'000000',
            '12-13':'FFFFFF','14-15':'FFFFFF','16-17':'FFFFFF','18-20':'FFFFFF',
            'FELNŐTT':'000000','35+':'000000','EGYÉB':'000000'}

INTERVAL = 5

def t2row(m):
    return 2 + m // INTERVAL

def build_excel(scheduled, num_tatami, break_start, break_end, start_hour=9):
    def m2t_h(m):
        t = start_hour*60 + m
        return f"{t//60:02d}:{t%60:02d}"

    total_end = max(x['end'] for x in scheduled)
    HDR_FILL  = PatternFill('solid', fgColor='1A3A6B')
    HDR_FONT  = Font(bold=True, color='FFFFFF', size=10)
    wb = Workbook()

    # ── Lista ──────────────────────────────────────────────────────────────
    ws_l = wb.active; ws_l.title = "Lista"
    ws_l.append(['Tatami','Kezdés','Befejezés','Perc','Korcsoport','Nem','Fegyvernem','Kategória','Fő'])
    for c in ws_l[1]:
        c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=Alignment(horizontal='center')
    ws_l.row_dimensions[1].height = 18

    for ev in scheduled:
        ws_l.append([f"T{ev['tatami']}", m2t_h(ev['start']), m2t_h(ev['end']),
                     ev['duration'], ev['age_group'], ev['gender'],
                     'Kata' if ev['discipline']=='kata' else 'Kumite',
                     ev['name'], ev['count']])
        r = ws_l.max_row
        bg = KATA_CLR.get(ev['age_group'],'E2E2E2') if ev['discipline']=='kata' else KUMI_CLR.get(ev['age_group'],'BFBFBF')
        fc = FONT_CLR.get(ev['age_group'],'000000')
        for c in ws_l[r]:
            c.fill=PatternFill('solid',fgColor=bg)
            c.font=Font(size=9,color=fc,bold=(ev['discipline']=='kumite'))
            c.alignment=Alignment(horizontal='center')
        ws_l[r][7].alignment = Alignment(horizontal='left')

    for i,w in enumerate([6,7,7,5,8,5,8,44,4],1):
        ws_l.column_dimensions[get_column_letter(i)].width = w

    # ── Menetrend (Gantt) ──────────────────────────────────────────────────
    ws_g = wb.create_sheet("Menetrend")
    ws_g.freeze_panes = 'B2'
    ws_g.column_dimensions['A'].width = 7
    for t in range(1, num_tatami+1):
        ws_g.column_dimensions[get_column_letter(t+1)].width = 22

    ws_g.row_dimensions[1].height = 24
    c = ws_g.cell(row=1,column=1,value='Idő')
    c.fill=HDR_FILL; c.font=Font(bold=True,color='FFFFFF',size=9)
    c.alignment=Alignment(horizontal='center',vertical='center')
    for t in range(1, num_tatami+1):
        c = ws_g.cell(row=1,column=t+1,value=f'Tatami {t}')
        c.fill=HDR_FILL; c.font=Font(bold=True,color='FFFFFF',size=11)
        c.alignment=Alignment(horizontal='center',vertical='center')

    BREAK_FILL = PatternFill('solid', fgColor='D0D0D0')
    end_row = t2row(total_end) + 4
    for t_min in range(0, total_end + INTERVAL*4, INTERVAL):
        r = t2row(t_min)
        if r > end_row: break
        ws_g.row_dimensions[r].height = 15
        tc = ws_g.cell(row=r,column=1,value=m2t_h(t_min) if t_min%15==0 else '')
        tc.font=Font(size=8,color='555555')
        tc.alignment=Alignment(horizontal='center',vertical='center')
        if break_start <= t_min < break_end:
            for col in range(1, num_tatami+2):
                ws_g.cell(row=r,column=col).fill = BREAK_FILL
            if t_min == break_start:
                c = ws_g.cell(row=r,column=2,value=f'── SZÜNET  /  BREAK  {m2t_h(break_start)}–{m2t_h(break_end)} ──')
                c.font=Font(size=9,bold=True,italic=True,color='555555')
                c.alignment=Alignment(horizontal='center')

    for ev in scheduled:
        r_s = t2row(ev['start']); r_e = t2row(ev['end']) - 1
        if r_e < r_s: r_e = r_s
        col = ev['tatami'] + 1
        bg = KATA_CLR.get(ev['age_group'],'E2E2E2') if ev['discipline']=='kata' else KUMI_CLR.get(ev['age_group'],'BFBFBF')
        fc = FONT_CLR.get(ev['age_group'],'000000')
        label = f"{ev['name']}\n{ev['count']} fő · {ev['duration']} min\n{m2t_h(ev['start'])}–{m2t_h(ev['end'])}"
        try:
            if r_e > r_s:
                ws_g.merge_cells(start_row=r_s,start_column=col,end_row=r_e,end_column=col)
        except: pass
        c = ws_g.cell(row=r_s,column=col)
        c.value=label; c.fill=PatternFill('solid',fgColor=bg)
        c.font=Font(size=8,color=fc,bold=(ev['discipline']=='kumite'))
        c.alignment=Alignment(wrap_text=True,vertical='top',horizontal='left')

    # ── Összesítő ─────────────────────────────────────────────────────────
    ws_s = wb.create_sheet("Összesítő")
    for i,w in enumerate([16,26,14,14,14,14],1):
        ws_s.column_dimensions[get_column_letter(i)].width = w

    ws_s['A1'] = 'KARATE VERSENY — MENETREND ÖSSZESÍTŐ'
    ws_s['A1'].font = Font(bold=True, size=13, color='1A3A6B')
    ws_s.merge_cells('A1:F1')
    ws_s['A2'] = (f'Kezdés: {m2t_h(0)}  |  Befejezés: {m2t_h(total_end)}  |  '
                  f'{num_tatami} tatami  |  Szünet: {m2t_h(break_start)}–{m2t_h(break_end)}  |  '
                  f'{len(scheduled)} slot')
    ws_s['A2'].font = Font(italic=True, size=10, color='555555')
    ws_s.merge_cells('A2:F2')

    ws_s.cell(row=4,column=1,value='TATAMI TERHELÉS').font = Font(bold=True,size=11,color='1A3A6B')
    for i,h in enumerate(['Tatami','Aktív perc','Befejezés','Slotok','Kata','Kumite'],1):
        c = ws_s.cell(row=5,column=i,value=h)
        c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=Alignment(horizontal='center')
    for t in range(1, num_tatami+1):
        ev = [e for e in scheduled if e['tatami']==t]
        active = sum(e['duration'] for e in ev)
        last   = max(e['end'] for e in ev) if ev else 0
        row_v  = [f'Tatami {t}',active,m2t_h(last),len(ev),
                  sum(1 for e in ev if e['discipline']=='kata'),
                  sum(1 for e in ev if e['discipline']=='kumite')]
        for i,v in enumerate(row_v,1):
            c = ws_s.cell(row=5+t,column=i,value=v)
            c.alignment=Alignment(horizontal='center')
            if i==1: c.font=Font(bold=True)

    ws_s.cell(row=14,column=1,value='KORCSOPORT ÜTEMEZÉS').font = Font(bold=True,size=11,color='1A3A6B')
    for i,h in enumerate(['Korcsoport','Kata kezd.','Kata vége','Kumite kezd.','Kumite vége','Korcsoport szabad'],1):
        c = ws_s.cell(row=15,column=i,value=h)
        c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=Alignment(horizontal='center')
    r = 16
    by_age_sched = defaultdict(lambda: {'kata':[],'kumite':[]})
    for e in scheduled: by_age_sched[e['age_group']][e['discipline']].append(e)
    for ag in AGE_ORDER:
        if ag not in by_age_sched: continue
        k_ev  = by_age_sched[ag]['kata']
        ku_ev = by_age_sched[ag]['kumite']
        ks  = m2t_h(min(e['start'] for e in k_ev))  if k_ev  else '–'
        ke  = m2t_h(max(e['end']   for e in k_ev))  if k_ev  else '–'
        kus = m2t_h(min(e['start'] for e in ku_ev)) if ku_ev else '–'
        kue = m2t_h(max(e['end']   for e in ku_ev)) if ku_ev else '–'
        done = max((e['end'] for e in k_ev+ku_ev),default=0)
        ws_s.cell(row=r,column=1,value=ag).font=Font(bold=True)
        for i,v in enumerate([ks,ke,kus,kue,m2t_h(done) if done else '–'],2):
            ws_s.cell(row=r,column=i,value=v).alignment=Alignment(horizontal='center')
        r += 1

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

# ─────────────────────────────────────────────────────────────────────────────
# APP LAYOUT
# ─────────────────────────────────────────────────────────────────────────────

# Hero
st.markdown('<div class="hero-title">Karate Verseny<br>Ütemező</div>', unsafe_allow_html=True)
st.markdown('<div class="hero-sub">Competition Schedule Generator · v3.0</div>', unsafe_allow_html=True)

# ─── SIDEBAR CONFIG ───────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown('<div class="section-header">⚙️ Konfiguráció</div>', unsafe_allow_html=True)

    num_tatami = st.number_input("Tatamik száma", min_value=1, max_value=20, value=7)

    col1, col2 = st.columns(2)
    with col1:
        start_hour = st.number_input("Kezdés (óra)", min_value=6, max_value=12, value=9)
    with col2:
        start_min  = st.number_input("Kezdés (perc)", min_value=0, max_value=59, value=0, step=5)

    st.markdown("**Szünet**")
    col3, col4 = st.columns(2)
    with col3:
        break_h_start = st.number_input("Szünet kezd. (óra)", min_value=9, max_value=18, value=12)
        break_h_end   = st.number_input("Szünet vége (óra)",  min_value=9, max_value=18, value=12)
    with col4:
        break_m_start = st.number_input("Szünet kezd. (perc)", min_value=0, max_value=59, value=0,  step=5)
        break_m_end   = st.number_input("Szünet vége (perc)",  min_value=0, max_value=59, value=15, step=5)

    buffer = st.number_input("Puffer tatamik között (perc)", min_value=0, max_value=15, value=5)

    st.markdown('<div class="section-header">📐 Időzítési szabályok</div>', unsafe_allow_html=True)

    split_max    = st.slider("Max fő / tatami (bracket split)", 8, 32, 16)
    b_kata_floor = st.number_input("B-kata slot minimum (perc)", min_value=10, max_value=60, value=35,
                                    help="A teljes kategória minimum időigénye (nem főnként) — zsűri felállás, ceremónia stb.")
    a_kata_floor = st.number_input("A-kata slot minimum (perc)", min_value=10, max_value=60, value=20,
                                    help="A teljes kategória minimum időigénye (nem főnként) — zsűri felállás, ceremónia stb.")
    kumite_floor = st.number_input("Kumite slot minimum (perc)", min_value=5,  max_value=30, value=15,
                                    help="A teljes kategória minimum időigénye (nem főnként) — kis mezőny esetén is legalább ennyi kell.")
    c_rate_big   = st.number_input("Nagy C-kata ráta (perc / fő, csak >16 főnél)", min_value=1.0, max_value=6.0, value=3.3, step=0.1,
                                    help="Ez az egyetlen per-főnkénti paraméter: >16 fős C-kata kategóriáknál a teljes idő = fő × ez az érték.")

# Assemble config
start_offset = start_hour * 60 + start_min   # used as reference base
break_start  = (break_h_start * 60 + break_m_start) - (start_hour * 60 + start_min)
break_end    = (break_h_end   * 60 + break_m_end)   - (start_hour * 60 + start_min)

rules = {
    'b_kata_floor': b_kata_floor,
    'a_kata_floor': a_kata_floor,
    'kumite_min_floor': kumite_floor,
    'c_kata_rate_big': c_rate_big,
}

def m2t_display(m):
    t = start_hour*60 + start_min + m
    return f"{t//60:02d}:{t%60:02d}"

# ─── STEP 1: UPLOAD ───────────────────────────────────────────────────────────
st.markdown('<p><span class="step-pill">1</span> Kategóriák feltöltése</p>', unsafe_allow_html=True)

uploaded = st.file_uploader(
    "Töltsd fel a kategória fájlt (kategoria_k.xlsx formátum)",
    type=["xlsx"],
    label_visibility="collapsed",
)

if not uploaded:
    st.markdown("""
    <div class="warning-box">
    📂 Várakozás a fájlra... A fájlnak tartalmaznia kell:
    <b>FIÚ / FÉRFI KATA</b>, <b>FIÚ / FÉRFI KUMITE</b>,
    <b>LÁNY / NŐI KATA</b>, <b>LÁNY / NŐI KUMITE</b> oszlopokat
    az <b>EDDIG NEVEZETTEK SZÁMA</b> párokkal.
    </div>
    """, unsafe_allow_html=True)
    st.stop()

# Load file
try:
    df = pd.read_excel(uploaded, header=0)
except Exception as e:
    st.error(f"Hiba a fájl olvasásakor: {e}")
    st.stop()

# ─── STEP 2: TIMING REVIEW ────────────────────────────────────────────────────
st.markdown('<p><span class="step-pill">2</span> Időzítés áttekintése és felülírása</p>', unsafe_allow_html=True)

raw_events = load_events(df, rules)

if not raw_events:
    st.error("Nem találtam aktív kategóriákat (nevezettszám > 0).")
    st.stop()

total_raw = sum(e['duration'] for e in raw_events)
min_theoretical = total_raw / num_tatami

col_stats = st.columns(4)
with col_stats[0]:
    st.markdown(f'<div class="stat-card"><div class="stat-value">{len(raw_events)}</div><div class="stat-label">Aktív kategória</div></div>', unsafe_allow_html=True)
with col_stats[1]:
    st.markdown(f'<div class="stat-card"><div class="stat-value">{total_raw}</div><div class="stat-label">Összes perc (Σ)</div></div>', unsafe_allow_html=True)
with col_stats[2]:
    st.markdown(f'<div class="stat-card"><div class="stat-value">{round(min_theoretical)}</div><div class="stat-label">Elméleti min. perc ({num_tatami} tatami)</div></div>', unsafe_allow_html=True)
with col_stats[3]:
    splits_needed = sum(1 for e in raw_events if e['count'] > split_max)
    st.markdown(f'<div class="stat-card"><div class="stat-value">{splits_needed}</div><div class="stat-label">Felosztandó kategória</div></div>', unsafe_allow_html=True)

st.caption(
    "**Idő (perc):** szerkeszthető — állítsd 0-ra a kihagyáshoz. "
    "**Összevon:** írj ugyanolyan azonosítót (pl. `1`) azokba a sorokba, amelyeket egyetlen kategóriaként szeretnél futtatni — "
    "a rendszer összeadja a létszámot és újraszámolja az időt."
)

# Build editable dataframe
edit_df = pd.DataFrame([{
    'Kategória':   e['name'],
    'Fő':          e['count'],
    'Fegyvernem':  e['discipline'].capitalize(),
    'Nem':         e['gender'],
    'Korcsoport':  e['age_group'],
    'Idő (perc)':  e['duration'],
    'Összevon':    '',
} for e in raw_events])

edited = st.data_editor(
    edit_df,
    column_config={
        'Idő (perc)': st.column_config.NumberColumn(min_value=0, max_value=300, step=5),
        'Összevon':   st.column_config.TextColumn(
            help="Azonos azonosítójú sorok egyetlen kategóriaként futnak (pl. írj '1'-et mindkét sorba)."
        ),
        'Kategória':  st.column_config.TextColumn(disabled=True),
        'Fő':         st.column_config.NumberColumn(disabled=True),
        'Fegyvernem': st.column_config.TextColumn(disabled=True),
        'Nem':        st.column_config.TextColumn(disabled=True),
        'Korcsoport': st.column_config.TextColumn(disabled=True),
    },
    hide_index=True,
    use_container_width=True,
    height=400,
    key="timing_editor",
    column_order=['Kategória','Fő','Korcsoport','Nem','Fegyvernem','Összevon','Idő (perc)'],
)

# ── Process merges and skips ──────────────────────────────────────────────────
merge_groups  = defaultdict(list)
standalone    = []
skipped_names = []

for i, row in edited.iterrows():
    dur = int(row['Idő (perc)'])
    mg  = str(row.get('Összevon', '') or '').strip()
    ev  = raw_events[i].copy()
    ev['duration'] = dur

    if mg:
        # Goes into merge group regardless of duration value
        merge_groups[mg].append(ev)
    elif dur == 0:
        skipped_names.append(row['Kategória'])
    else:
        standalone.append(ev)

# Resolve each merge group into a single event
merged_previews = []
for mg_id, evts in merge_groups.items():
    total_count = sum(e['count'] for e in evts)
    # Combined display name
    combined_name = ' + '.join(e['name'] for e in evts)
    # All should be same discipline/gender; take from largest entry
    primary  = max(evts, key=lambda x: x['count'])
    disc     = primary['discipline']
    gender   = primary['gender']
    # Recalculate duration from merged count using primary category's name for rate lookup
    if disc == 'kata':
        new_dur = estimate_kata(total_count, primary['name'], rules)
    else:
        new_dur = estimate_kumite(total_count, primary['name'], rules)
    # Age group: take youngest represented
    ag = min((e['age_group'] for e in evts),
             key=lambda x: AGE_ORDER.index(x) if x in AGE_ORDER else 99)

    merged_event = {
        'name': combined_name, 'count': total_count, 'duration': new_dur,
        'age_group': ag, 'discipline': disc, 'gender': gender,
    }
    standalone.append(merged_event)
    merged_previews.append({
        'Azonosító': mg_id,
        'Összevont kategória': combined_name,
        'Összes fő': total_count,
        'Új idő (perc)': new_dur,
    })

active_events = standalone

# ── Info boxes ────────────────────────────────────────────────────────────────
if merged_previews:
    st.markdown('<div class="section-header" style="margin-top:1rem;">🔀 Összevonások előnézete</div>', unsafe_allow_html=True)
    st.dataframe(pd.DataFrame(merged_previews), hide_index=True, use_container_width=True)

if skipped_names:
    skip_html = "<br>".join(f"• {n}" for n in skipped_names)
    st.markdown(f'<div class="skip-box">🚫 <b>{len(skipped_names)} kihagyott kategória (idő = 0):</b><br>{skip_html}</div>', unsafe_allow_html=True)

# ─── STEP 3: GENERATE ─────────────────────────────────────────────────────────
st.markdown('<p><span class="step-pill">3</span> Ütemezés generálása</p>', unsafe_allow_html=True)

if st.button("🥋 Ütemezés generálása", use_container_width=True):

    with st.spinner("Ütemezés futtatása..."):
        split_evts = split_events(active_events, split_max)
        scheduled  = run_scheduler(split_evts, num_tatami, break_start, break_end, buffer)

    total_end = max(x['end'] for x in scheduled)

    st.markdown("---")

    # End time + key stats
    col_a, col_b, col_c = st.columns([2,1,1])
    with col_a:
        st.markdown(f'<div class="stat-card"><div style="font-family:\'DM Mono\',monospace;font-size:0.7rem;color:#5a5f6e;letter-spacing:2px;text-transform:uppercase;">Verseny várható vége</div><div class="end-time-big">{m2t_display(total_end)}</div></div>', unsafe_allow_html=True)
    with col_b:
        st.markdown(f'<div class="stat-card"><div class="stat-value">{len(scheduled)}</div><div class="stat-label">Ütemezett slot</div></div>', unsafe_allow_html=True)
    with col_c:
        splits_count = sum(1 for e in scheduled if e.get('num_brackets',1) > 1)
        st.markdown(f'<div class="stat-card"><div class="stat-value">{splits_count}</div><div class="stat-label">Felosztott bracket</div></div>', unsafe_allow_html=True)

    # Tatami load bars
    st.markdown('<div class="section-header">Tatami terhelés</div>', unsafe_allow_html=True)
    for t in range(1, num_tatami+1):
        ev_t   = [e for e in scheduled if e['tatami']==t]
        active = sum(e['duration'] for e in ev_t)
        last   = max(e['end'] for e in ev_t) if ev_t else 0
        pct    = min(active / max(total_end, 1), 1.0)
        bar_w  = int(pct * 100)
        kata_n = sum(1 for e in ev_t if e['discipline']=='kata')
        kumi_n = sum(1 for e in ev_t if e['discipline']=='kumite')
        st.markdown(f"""
        <div class="tatami-bar-wrap">
          <div class="tatami-label">Tatami {t} — {m2t_display(last)} · {active} perc aktív · {kata_n} kata / {kumi_n} kumite</div>
          <div style="background:#2a2d36;border-radius:4px;height:10px;overflow:hidden;">
            <div style="background:linear-gradient(90deg,#f5a623,#e05c2a);width:{bar_w}%;height:100%;border-radius:4px;"></div>
          </div>
        </div>
        """, unsafe_allow_html=True)

    # Age group timeline table
    st.markdown('<div class="section-header">Korcsoport ütemezés</div>', unsafe_allow_html=True)
    by_age_sched = defaultdict(lambda: {'kata':[],'kumite':[]})
    for e in scheduled: by_age_sched[e['age_group']][e['discipline']].append(e)

    summary_rows = []
    for ag in AGE_ORDER:
        if ag not in by_age_sched: continue
        k_ev  = by_age_sched[ag]['kata']
        ku_ev = by_age_sched[ag]['kumite']
        done  = max((e['end'] for e in k_ev+ku_ev), default=0)
        summary_rows.append({
            'Korcsoport':   ag,
            'Kata kezd.':   m2t_display(min(e['start'] for e in k_ev)) if k_ev else '–',
            'Kata vége':    m2t_display(max(e['end']   for e in k_ev)) if k_ev else '–',
            'Kumite kezd.': m2t_display(min(e['start'] for e in ku_ev)) if ku_ev else '–',
            'Kumite vége':  m2t_display(max(e['end']   for e in ku_ev)) if ku_ev else '–',
            'Szabad':       m2t_display(done) if done else '–',
        })
    st.dataframe(pd.DataFrame(summary_rows), hide_index=True, use_container_width=True)

    # Download
    st.markdown('<div class="section-header">Letöltés</div>', unsafe_allow_html=True)
    excel_buf = build_excel(scheduled, num_tatami, break_start, break_end, start_hour)
    st.download_button(
        label="⬇️ Menetrend letöltése (.xlsx)",
        data=excel_buf,
        file_name="karate_menetrend.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
