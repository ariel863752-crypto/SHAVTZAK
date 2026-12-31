"""
test_scheduler.py — בדיקות אוטומטיות למנוע השיבוץ.
 
הרצה:   python test_scheduler.py        (או:  pytest test_scheduler.py)

כל בדיקה מתארת תרחיש קטן שבו ברור מראש מה התוצאה הנכונה.
חלק מהבדיקות הן בדיוק התרחישים שבהם הגרסה הקודמת נכשלה.
"""
import scheduler as sc
from scheduler import Config, Directive


def S(sid, name=None, exempt='', roles='', blocked=''):
    s, _ = sc.soldier_from_row({'personal_id': sid, 'full_name': name or f'חייל {sid}',
                                'exemptions': exempt, 'roles': roles, 'blocked_hours': blocked})
    return s


def T(tid, name, req, shift, rest, shared, hours='all', roles='', intensity=5, block='', priority=5):
    t, _ = sc.task_from_row({'task_no': tid, 'name': name, 'required': req, 'shift_hours': shift,
                             'rest_hours': rest, 'shared': shared, 'active_hours': hours,
                             'required_roles': roles, 'intensity': intensity,
                             'blocked_roles': block, 'priority': priority})
    return t


def squad(n, start=1):
    return [S(1000 + i) for i in range(start, start + n)]


def run(soldiers, tasks, directives=None, time_limit=10, **kw):
    cfg = Config(time_limit=time_limit, **kw)
    res = sc.solve_schedule(soldiers, tasks, cfg, directives)
    assert res['metrics']['hard_violations'] == [], res['metrics']['hard_violations']
    return res


def who(res, task_name):
    """{(התחלה, סיום): [שמות]} למשימה"""
    out = {}
    for sid, k, _ in res['assign']:
        sh = res['shifts'][k]
        if sh.task.name == task_name:
            key = (sc.fmt_clock(sh.start, res['cfg'].day_start), sc.fmt_clock(sh.end, res['cfg'].day_start))
            out.setdefault(key, []).append(sid)
    return out


# ── פענוח זמנים ───────────────────────────────────────────────────
def test_parse_end_is_exclusive():
    iv, bad = sc.parse_ranges('8-20', True)
    assert iv == [(480, 1200)] and not bad          # 12 שעות, לא 13
    iv, _ = sc.parse_ranges('08:30-16:00', False)
    assert iv == [(510, 960)]                        # בדיוק 08:30 עד 16:00
    iv, _ = sc.parse_ranges('22-6', True)
    assert iv == [(1320, 1800)]                      # חוצה חצות, 8 שעות
    assert sc.parse_ranges('', True)[0] == [(0, 1440)]
    assert sc.parse_ranges('', False)[0] == []
    assert sc.parse_ranges('all', False)[0] == [(0, 1440)]
    assert sc.to_horizon(sc.parse_ranges('6,7,8', True)[0], 0) == [(360, 540)]
    assert sc.parse_ranges('8-abc', True)[1] == ['8-abc']


def test_horizon_keeps_night_in_one_piece():
    night, _ = sc.parse_ranges('22-6', True)
    assert sc.to_horizon(night, 6 * 60) == [(960, 1440)]          # יממה מ-06:00: רצף אחד
    assert sc.to_horizon(night, 0) == [(0, 360), (1320, 1440)]    # יממה מחצות: נחתך


# ── הבאגים מהגרסה הקודמת ─────────────────────────────────────────
def test_night_task_crossing_midnight():
    res = run(squad(6), [T(1, 'שמירת לילה', 1, 4, 8, False, '22-6')])
    w = who(res, 'שמירת לילה')
    assert sorted(w) == [('02:00', '06:00'), ('22:00', '02:00')]
    assert res['metrics']['short_minutes'] == 0
    assert w[('22:00', '02:00')] != w[('02:00', '06:00')]         # לא אותו חייל ברצף


def test_no_phantom_shortage_on_8_to_20():
    res = run(squad(6), [T(1, 'מטבח', 1, 4, 0, False, '8-20')])
    assert sorted(who(res, 'מטבח')) == [('08:00', '12:00'), ('12:00', '16:00'), ('16:00', '20:00')]
    assert res['metrics']['short_minutes'] == 0
    assert not res['warnings']


def test_block_until_half_past():
    # חסום 08:30–16:00: יכול לשמור 06:30–08:30 ו-16:00–18:00, לא יכול 08:30–10:30
    s = [S(1, blocked='08:30-16:00')]
    res = run(s, [T(1, 'א', 1, 2, 0, False, '06:30-08:30'),
                  T(2, 'ב', 1, 2, 0, False, '16:00-18:00'),
                  T(3, 'ג', 1, 2, 0, False, '08:30-10:30')])
    assert who(res, 'א') and who(res, 'ב') and not who(res, 'ג')
    assert res['metrics']['short_minutes'] == 120


def test_same_soldier_never_twice_in_one_shift():
    # כוננות דורשת 2, רק חייל אחד כשיר → תקן אחד מאויש ואחד מדווח כחוסר
    soldiers = [S(1), S(2, exempt='1')]
    res = run(soldiers, [T(1, 'כוננות', 2, 24, 0, True), T(2, 'שמירה', 1, 4, 0, False)])
    w = who(res, 'כוננות')
    assert sum(len(v) for v in w.values()) == 1
    assert res['metrics']['short_slots'] == 1
    assert 'כוננות' == res['shortage_reasons'][0]['משימה']


def test_standby_allowed_in_parallel_to_exclusive():
    res = run([S(1)], [T(1, 'שמירה', 1, 4, 0, False, '8-12'), T(2, 'כוננות', 1, 24, 0, True)])
    assert res['metrics']['short_minutes'] == 0          # חייל אחד מחזיק את שתיהן


def test_two_exclusive_tasks_never_overlap():
    res = run([S(1)], [T(1, 'שמירה', 1, 4, 0, False, '8-12'), T(2, 'סיור', 1, 4, 0, False, '10-14')])
    assert res['metrics']['short_slots'] == 1


# ── סדר העדיפויות ────────────────────────────────────────────────
def test_coverage_beats_rest():
    # 2 חיילים, שמירה 24/7 במשמרות של 4 עם מנוחה 8: אי אפשר גם לכסות וגם לנוח
    res = run(squad(2), [T(1, 'שמירה', 1, 4, 8, False)])
    assert res['metrics']['short_minutes'] == 0
    assert len(res['metrics']['rest_violations']) > 0


def test_rest_kept_when_possible():
    # 3 חיילים: אפשר לכסות עם מנוחה מלאה (4 עבודה, 8 מנוחה)
    res = run(squad(3), [T(1, 'שמירה', 1, 4, 8, False)])
    assert res['metrics']['short_minutes'] == 0
    assert res['metrics']['rest_violations'] == []


def test_priority_decides_what_stays_empty():
    # חייל אחד, שתי משימות באותן שעות: המשימה הקריטית מאוישת
    res = run([S(1)], [T(1, 'מטבח', 1, 4, 0, False, '8-12', priority=2),
                       T(2, 'ש"ג', 1, 4, 0, False, '8-12', priority=9)])
    assert who(res, 'ש"ג') and not who(res, 'מטבח')


def test_certification_and_blocked_roles():
    soldiers = [S(1, roles='נהג'), S(2, roles='קצין'), S(3)]
    res = run(soldiers, [T(1, 'סיור', 2, 4, 0, False, '8-12', roles='נהג'),
                         T(2, 'מטבח', 1, 4, 0, False, '8-12', block='קצין')])
    patrol = [sid for v in who(res, 'סיור').values() for sid in v]
    assert '1' in patrol and '2' in patrol
    assert who(res, 'מטבח') == {('08:00', '12:00'): ['3']}
    assert res['metrics']['short_minutes'] == 0


def test_continuous_night_rest():
    # 8 חיילים, שמירה אחת 24/7: כולם אמורים לקבל 7 שעות רצופות, ורובם בלילה
    res = run(squad(8), [T(1, 'שמירה', 1, 4, 8, False)])
    m = res['metrics']
    assert m['short_minutes'] == 0 and m['full_rest'] == 8
    assert m['full_night_rest'] >= 6
    assert m['hours_gap'] <= 4


def test_fairness_ignores_who_holds_standby():
    # הכונן לא "נענש": כוננות בעצימות 1 שקולה למשמרת שמירה אחת, לא ל-24 שעות עבודה
    res = run(squad(4), [T(1, 'שמירה', 1, 4, 8, False, intensity=6),
                         T(2, 'כוננות', 1, 24, 0, True, intensity=1)])
    m = res['metrics']
    assert m['short_minutes'] == 0
    assert m['hours_gap'] <= 4 and m['load_gap'] <= 24


# ── הנחיות מפקד ──────────────────────────────────────────────────
def test_commander_directives():
    soldiers = squad(4)
    tasks = [T(1, 'שמירה', 1, 4, 8, False)]
    d = [Directive(sid='1001', tid=1, kind='must_not'),
         Directive(sid='1002', tid=1, kind='must', hours_clock=[(22 * 60, 26 * 60)])]
    res = run(soldiers, tasks, d)
    w = who(res, 'שמירה')
    assert all('1001' not in v for v in w.values())
    assert w[('22:00', '02:00')] == ['1002']


def test_contradicting_must_directives_are_reported():
    tasks = [T(1, 'שמירה', 1, 4, 0, False, '8-12'), T(2, 'סיור', 1, 4, 0, False, '8-12')]
    d = [Directive('1001', 1, 'must'), Directive('1001', 2, 'must')]
    res = run(squad(2), tasks, d)
    assert any('סותרות' in w for w in res['warnings'])
    assert res['metrics']['short_minutes'] == 0


# ── עקביות בין הפותר לפונקציית ההערכה ───────────────────────────
def platoon(n=30):
    soldiers = []
    for i in range(n):
        roles = []
        if i % 6 == 0:
            roles.append('מפקד')
        if i % 5 == 1:
            roles.append('נהג')
        if i % 10 == 3:
            roles.append('חובש')
        if i % 8 == 4:
            roles.append('חמ"ל')
        blocked = '08:00-12:30' if i % 9 == 5 else ('14-18' if i % 11 == 7 else '')
        soldiers.append(S(2000 + i, f'חייל {i + 1}', roles=','.join(roles), blocked=blocked,
                          exempt='4' if i % 7 == 6 else ''))
    tasks = [
        T(1, 'ש"ג', 2, 4, 8, False, 'all', intensity=6, priority=9),
        T(2, 'סיור', 4, 6, 8, False, 'all', roles='מפקד,נהג', intensity=8, priority=8),
        T(3, 'תצפית', 1, 3, 6, False, 'all', intensity=5, priority=7),
        T(4, 'מטבח', 2, 7, 4, False, '06:00-20:00', intensity=4, priority=3, block='מפקד'),
        T(5, 'חמ"ל', 1, 8, 8, False, 'all', roles='חמ"ל', intensity=3, priority=8),
        T(6, 'כוננות', 5, 24, 0, True, 'all', roles='מפקד,נהג,חובש', intensity=1, priority=6),
    ]
    return soldiers, tasks


def test_objectives_match_evaluator():
    soldiers, tasks = platoon(30)
    res = run(soldiers, tasks, time_limit=20)
    m, stages = res['metrics'], {s['שלב'][0]: s for s in res['stages']}
    assert all(s['_status'] in ('OPTIMAL', 'FEASIBLE') for s in res['stages'])
    assert stages['1']['ערך'] == m['short_weighted']            # שלב 1 = מדד הכיסוי
    assert m['wellbeing'] <= stages['2']['ערך']                 # שלב 2 נשמר גם אחרי שלב 3
    assert m['load_std'] < res['baseline_metrics']['load_std']  # ושלב 3 משפר את ההוגנות
    b = res['baseline_metrics']
    assert m['short_weighted'] <= b['short_weighted']
    assert (m['short_weighted'], m['wellbeing']) <= (b['short_weighted'], b['wellbeing'])


def test_shortage_is_minimal_and_explained():
    # 10 חיילים למחלקה של 30: חוסר בלתי נמנע, והמערכת מסבירה כל חוסר
    soldiers, tasks = platoon(10)
    res = run(soldiers, tasks, time_limit=15)
    m = res['metrics']
    assert m['short_minutes'] > 0
    assert len(res['shortage_reasons']) == len(m['shortages'])
    assert m['short_weighted'] <= res['baseline_metrics']['short_weighted']


def test_evaluator_catches_a_bad_manual_schedule():
    # שבצ"ק "ידני" שגוי: אותו חייל בשתי משימות בלעדיות באותו זמן + בלי הסמכה
    soldiers = [S(1), S(2)]
    tasks = [T(1, 'שמירה', 1, 4, 0, False, '8-12'), T(2, 'סיור', 1, 4, 0, False, '8-12', roles='נהג')]
    cfg = Config()
    shifts, _ = sc.prepare(soldiers, tasks, cfg)
    bad = [('1', 0, None), ('1', 1, 'נהג')]
    hard = sc.evaluate(soldiers, shifts, bad, cfg)['hard_violations']
    assert any(h.startswith('H4') for h in hard) and any(h.startswith('H2') for h in hard)


# ── שבצ"ק של כמה ימים ────────────────────────────────────────────
def SA(sid, absences='', blocked='', roles=''):
    s, w = sc.soldier_from_row({'personal_id': sid, 'full_name': f'חייל {sid}', 'exemptions': '',
                                'roles': roles, 'blocked_hours': blocked, 'absences': absences})
    assert w == [], w
    return s


def multi(soldiers, tasks, days, time_limit=6, **kw):
    res = sc.solve_multi(soldiers, tasks, Config(time_limit=time_limit, **kw), days=days)
    assert res['metrics']['hard_violations'] == [], res['metrics']['hard_violations']
    return res


def test_absences_are_parsed():
    days, partial, bad = sc.parse_absences('1, 4(14-18), 6-7')
    assert days == {1, 6, 7} and partial == {4: [(14 * 60, 18 * 60)]} and bad == []
    assert sc.parse_absences('3.0')[0] == {3}
    assert sc.parse_absences('2(8-12, 16-20)')[1] == {2: [(480, 720), (960, 1200)]}
    assert sc.parse_absences('')[0] == set()
    assert sc.parse_absences('שלישי')[2] == ['שלישי']


def test_one_day_multi_equals_single_day():
    """שבצ"ק של יום אחד דרך solve_multi זהה לשיבוץ היומי הרגיל"""
    tasks = [T(1, 'שמירה', 1, 4, 8, False)]
    a = run(squad(6), tasks)
    b = multi(squad(6), tasks, 1, time_limit=10)
    assert b['num_days'] == 1 and b['metrics']['coverage_pct'] == a['metrics']['coverage_pct'] == 100
    assert len(b['rows']) == 6 and sc.num_days_of(b['rows']) == 1


def test_whole_day_absence_is_respected():
    soldiers = [SA(1), SA(2), SA(3, absences='2'), SA(4)]
    res = multi(soldiers, [T(1, 'שמירה', 1, 6, 0, False)], 3)
    assert res['absent'] == {2: ['3']}
    assert not any(r['personal_id'] == '3' for r in sc.rows_of_day(res['rows'], 2))
    assert any(r['personal_id'] == '3' for r in res['rows'])
    assert res['metrics']['soldiers']['3']['days_present'] == 2
    assert res['metrics']['coverage_pct'] == 100


def test_partial_absence_blocks_only_that_day():
    soldiers = [SA(1, absences='2(6-18)'), SA(2)]
    res = multi(soldiers, [T(1, 'שמירה', 1, 6, 0, False, hours='6-18')], 2)
    day2 = [r['personal_id'] for r in sc.rows_of_day(res['rows'], 2)]
    assert day2 == ['2', '2']
    day1 = {r['personal_id'] for r in sc.rows_of_day(res['rows'], 1)}
    assert day1 == {'1', '2'}


def test_rest_carries_over_midnight_of_the_schedule():
    """מי שסיים משמרת בסוף היום לא מקבל את המשמרת הראשונה של מחר, כשיש מי שיחליף"""
    tasks = [T(1, 'לילה', 1, 6, 8, False, hours='0-6'), T(2, 'בוקר', 1, 6, 8, False, hours='6-12')]
    res = multi(squad(4), tasks, 3)
    assert res['metrics']['rest_violations'] == []
    for d in (2, 3):
        prev_night = {r['personal_id'] for r in sc.rows_of_day(res['rows'], d - 1) if r['task_name'] == 'לילה'}
        morning = {r['personal_id'] for r in sc.rows_of_day(res['rows'], d) if r['task_name'] == 'בוקר'}
        assert not (prev_night & morning)


def test_rest_carry_violation_is_reported_when_unavoidable():
    tasks = [T(1, 'לילה', 1, 6, 8, False, hours='0-6'), T(2, 'בוקר', 1, 6, 8, False, hours='6-12')]
    res = multi([SA(1)], tasks, 2)
    assert res['metrics']['coverage_pct'] == 100          # כיסוי גובר על מנוחה
    assert any('מאתמול' in v['after'] for v in res['metrics']['rest_violations'])


def test_load_is_balanced_across_days():
    """משימה אחת ביום, שלושה חיילים, שלושה ימים: כל אחד מקבל יום אחד"""
    res = multi(squad(3), [T(1, 'משימה', 1, 8, 0, False, hours='8-16')], 3)
    per = {}
    for r in res['rows']:
        per[r['personal_id']] = per.get(r['personal_id'], 0) + 1
    assert sorted(per.values()) == [1, 1, 1], per
    assert res['metrics']['hours_gap'] == 0


def test_absent_soldier_does_not_have_to_catch_up():
    """מי שחזר מהיעדרות לא מקבל את כל המשמרות כדי להשלים את מה שהחסיר"""
    soldiers = [SA(1, absences='1-2'), SA(2), SA(3)]
    res = multi(soldiers, [T(1, 'משימה', 1, 8, 0, False, hours='8-16')], 4)
    late = [r['personal_id'] for d in (3, 4) for r in sc.rows_of_day(res['rows'], d)]
    assert late.count('1') <= 1, late


def test_multi_day_tables():
    res = multi(squad(4), [T(1, 'שמירה', 1, 6, 0, False)], 2)
    tt = sc.task_table(res['rows'], 360)
    assert list(tt['יום'].unique()) == [1, 2] and len(tt) == 8
    grid = sc.soldier_grid(sc.rows_of_day(res['rows'], 2), [('1001', 'א'), ('1002', 'ב')], 360, absent=['1002'])
    assert set(grid.iloc[1, 1:]) == {'לא נמצא'}
    assert 'ימי נוכחות' in sc.summary_table(res['metrics']).columns
    cmp_ = sc.comparison_table(res['baseline_metrics'], res['metrics'], 4)
    assert any('ימי-חייל' in x for x in cmp_['מדד'])


def test_result_is_never_worse_than_the_baseline():
    """גם כשזמן החישוב קצר מאוד לבעיה גדולה, התוצאה אינה גרועה מהשיבוץ הבסיסי לפי סדר העדיפות"""
    soldiers, tasks = platoon(60)
    res = sc.solve_schedule(soldiers, tasks, Config(time_limit=3))
    assert res['metrics']['hard_violations'] == []
    assert sc._rank(soldiers, res['metrics']) <= sc._rank(soldiers, res['baseline_metrics'])


def test_board_layout():
    """תצוגת הלוח: עמדות כעמודות, X כשהעמדה לא פעילה, ומשימות של יום שלם בצד"""
    tasks = [T(1, 'ש"ג', 1, 3, 6, False, '17-8'), T(2, 'עמדה צהובה', 1, 3, 6, False, 'all'),
             T(3, 'סיור', 3, 24, 0, True, 'all', roles='מפקד'), T(4, 'מטבח', 1, 24, 0, False, 'all')]
    soldiers = squad(12) + [S(2000, roles='מפקד')]
    res = multi(soldiers, tasks, 2, time_limit=5, day_start=480)
    b = sc.board(res['rows'], 480)
    assert [c['name'] for c in b['columns']] == ['ש"ג', 'עמדה צהובה']
    assert [c['name'] for c in b['side']] == ['סיור', 'מטבח']
    assert len(b['days']) == 2
    d = b['days'][0]
    assert [d['labels'][t] for t in d['times']] == ['08:00', '11:00', '14:00', '17:00', '20:00', '23:00', '02:00', '05:00']
    assert d['cells'][1, d['times'][0]] is None                       # ש"ג לא פעיל ב-08:00
    assert d['cells'][1, d['times'][3]]['names']                      # ב-17:00 יש שומר
    patrol = d['side'][3]
    assert len(patrol) == 3 and patrol[0]['role'] == 'מפקד'
    assert len(d['side'][4]) == 1


if __name__ == '__main__':
    import sys
    import time
    import traceback
    tests = [(n, f) for n, f in sorted(globals().items()) if n.startswith('test_') and callable(f)]
    failed = 0
    for name, fn in tests:
        t0 = time.time()
        try:
            fn()
            print(f'✅ {name}  ({time.time() - t0:.1f}s)')
        except Exception:
            failed += 1
            print(f'❌ {name}')
            traceback.print_exc()
    print(f'\n{len(tests) - failed}/{len(tests)} בדיקות עברו')
    sys.exit(1 if failed else 0)


# ── גרסה 3: משוב ממשתמשים ────────────────────────────────────────
def _build(s_rows, t_rows, d_rows=None):
    return sc.build_objects(s_rows, t_rows, d_rows or [])


def test_names_instead_of_numbers():
    # בלי מספר אישי ובלי מס"ד: השם הוא המזהה, ופטורים והנחיות נכתבים לפי שם המשימה
    s_rows = [{'full_name': 'דנה', 'exemptions': 'מטבח'}, {'full_name': 'רון'}, {'full_name': 'גיל'}]
    t_rows = [{'name': 'ש"ג', 'required': 1, 'shift_hours': 4},
              {'name': 'מטבח', 'required': 1, 'shift_hours': 12, 'active_hours': '8-20'}]
    d_rows = [{'personal_id': 'רון', 'task_no': 'ש"ג', 'kind': 'אסור', 'hours': ''}]
    S_, T_, D_, W = _build(s_rows, t_rows, d_rows)
    assert [s.sid for s in S_] == ['דנה', 'רון', 'גיל'] and not W
    assert sorted(t.tid for t in T_) == [1, 2]
    kitchen = next(t for t in T_ if t.name == 'מטבח')
    assert S_[0].exempt == {kitchen.tid}
    assert D_[0].sid == 'רון' and D_[0].tid == next(t.tid for t in T_ if t.name == 'ש"ג')
    res = run(S_, T_, D_)
    assert 'רון' not in {sid for v in who(res, 'ש"ג').values() for sid in v}
    assert 'דנה' not in {sid for v in who(res, 'מטבח').values() for sid in v}


def test_role_alternatives():
    # "נהג סוואנה / נהג טיגריס" = אחת מהשתיים מספיקה
    soldiers = [S(1, roles='נהג טיגריס'), S(2)]
    res = run(soldiers, [T(1, 'כרמל', 1, 24, 0, False, roles='נהג סוואנה / נהג טיגריס')])
    assert res['metrics']['short_slots'] == 0
    assert who(res, 'כרמל') == {('06:00', '06:00'): ['1']}


def test_blank_shift_is_whole_window():
    t, _ = sc.task_from_row({'task_no': 1, 'name': 'מטבח', 'required': 1, 'shift_hours': '',
                             'active_hours': '08:00-21:00'})
    shifts, _ = sc.prepare([S(1)], [t], Config(day_start=360))
    assert [(sh.start, sh.end) for sh in shifts] == [(120, 900)]     # משמרת אחת של 13 שעות


def test_overlap_with_specific_task_or_group():
    # כרמל (כוננות) יכולה לחפוף עם עמדות, אבל לא עם החמ"ל
    s_rows = [{'full_name': 'א', 'roles': 'חמליסט'}, {'full_name': 'ב'}]
    t_rows = [{'name': 'כרמל', 'required': 2, 'shift_hours': 24, 'shared': 'עמדות'},
              {'name': 'עמדה צפונית', 'required': 1, 'shift_hours': 24, 'group': 'עמדות'},
              {'name': 'חמ"ל', 'required': 1, 'shift_hours': 24, 'required_roles': 'חמליסט', 'priority': 9}]
    S_, T_, _, W = _build(s_rows, t_rows)
    assert not W
    carmel = T_[0]
    assert carmel.ok_with == {T_[1].tid} and carmel.soft and not carmel.shared
    res = run(S_, T_)
    # רק ב' פנוי לכרמל ולעמדה; א' בחמ"ל ולכן לא בכרמל → חוסר אחד בכרמל
    assert who(res, 'עמדה צפונית') == {('06:00', '06:00'): ['ב']}
    assert who(res, 'חמ"ל') == {('06:00', '06:00'): ['א']}
    assert who(res, 'כרמל') == {('06:00', '06:00'): ['ב']}
    assert res['metrics']['short_slots'] == 1


def test_same_team():
    s_rows = [{'full_name': f'{tm}{i}', 'team': tm} for tm in 'אב' for i in range(3)]
    t_rows = [{'name': 'כוננות', 'required': 3, 'shift_hours': 8, 'same_team': 'כן', 'rest_hours': 0}]
    S_, T_, _, W = _build(s_rows, t_rows)
    res = run(S_, T_)
    assert res['metrics']['short_slots'] == 0
    team_of = {s.sid: s.team for s in S_}
    for names in who(res, 'כוננות').values():
        assert len({team_of[n] for n in names}) == 1, names


def test_read_workbook_and_board_groups(tmp_path):
    import pandas as pd
    path = tmp_path / 'one.xlsx'
    with pd.ExcelWriter(path) as w:
        pd.DataFrame({'שם מלא': ['א', 'ב', 'ג'], 'הסמכות': ['', '', '']}).to_excel(w, 'חיילים', index=False)
        pd.DataFrame({'שם המשימה': ['ש"ג', 'כרמל'], 'כמה אנשים': [1, 2], 'משך משמרת (שעות)': [4, None],
                      'קבוצה': ['עמדות', 'כוננות'], 'יכולה לחפוף עם': ['', 'עמדות']}).to_excel(w, 'משימות', index=False)
    s_df, t_df, d_df = sc.read_workbook(path)
    assert d_df is None and len(s_df) == 3 and len(t_df) == 2
    sr, tr = sc.rows_from_excel(s_df, t_df)
    S_, T_, _, W = _build(sr, tr)
    assert not W and T_[1].shift == 0 and T_[1].ok_with == {T_[0].tid}
    res = sc.solve_multi(S_, T_, Config(time_limit=5), [], days=1)
    b = sc.board(res['rows'], 360)
    assert [c['name'] for c in b['columns']] == ['ש"ג'] and [c['name'] for c in b['side']] == ['כרמל']
    assert sc.board_header_groups(b) == [('עמדות', 1), ('משימות ליום שלם', 1)]


def test_shift_longer_than_a_day_keeps_the_same_crew():
    # משמרת של 48 שעות: אותם שני חיילים ביום 1 וביום 2, וצוות חדש ביום 3
    s_rows = [{'full_name': f'ח{i}'} for i in range(10)]
    t_rows = [{'name': 'כוננות', 'required': 2, 'shift_hours': 48, 'shared': 'הכל'},
              {'name': 'ש"ג', 'required': 1, 'shift_hours': 4}]
    S_, T_, D_, W = sc.build_objects(s_rows, t_rows, [])
    res = sc.solve_multi(S_, T_, Config(day_start=480, time_limit=5), D_, days=4)
    crew = {}
    for r in res['rows']:
        if r['task_name'] == 'כוננות':
            crew.setdefault(r['start_min'] // sc.DAY + 1, set()).add(r['soldier_name'])
    assert crew[1] == crew[2] and crew[3] == crew[4] and len(crew[1]) == 2
    assert not [w for w in res['warnings'] if 'כוננות' in w]
