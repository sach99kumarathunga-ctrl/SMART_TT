"""
scheduler.py  –  Core scheduling engine (no GUI dependency)
"""
from collections import defaultdict, Counter
from datetime import datetime

TIME_SLOTS = [
    (1,  "7:40 - 8:15",   "Period 1", False),
    (2,  "8:15 - 8:30",   "Register Marking", True),
    (3,  "8:30 - 9:10",   "Period 2", False),
    (4,  "9:10 - 9:50",   "Period 3", False),
    (5,  "9:50 - 10:25",  "Period 4", False),
    (6,  "10:25 - 10:50", "Interval", True),
    (7,  "10:50 - 10:55", "Seiri Time", True),
    (8,  "10:55 - 11:35", "Period 5", False),
    (9,  "11:35 - 12:15", "Period 6", False),
    (10, "12:15 - 1:00",  "Period 7", False),
    (11, "12:45 - 1:00",  "Lunch Break", True),
    (12, "1:00 - 1:45",   "Period 8", False),
]
PERIOD_SNS = [s[0] for s in TIME_SLOTS if not s[3]]  # teaching slot numbers
DAYS       = ["Monday","Tuesday","Wednesday","Thursday","Friday"]
SLOT_ROW   = {sn: sn + 4 for sn, *_ in TIME_SLOTS}

def schedule_all(class_subjects_map):
    """
    Constraint-based scheduler.
    class_subjects_map: {class_name: [(code,name,tid,pw,room,notes), ...]}
    Returns: (slots, conflicts)
      slots: {class_name: {day(1-5): {slot_num: (code,name,tid,room) or None}}}
      conflicts: {(class_name, code): remaining_unplaced}
    """
    all_classes = list(class_subjects_map.keys())
    slots = {cls: {d: {p: None for p in PERIOD_SNS} for d in range(1,6)}
             for cls in all_classes}

    teacher_busy     = set()   # (tid, day, period)
    class_day_load   = defaultdict(int)
    teacher_day_load = defaultdict(int)
    subj_day_placed  = defaultdict(int)

    MAX_PER_DAY = len(PERIOD_SNS)  # 8
    MAX_TEACHER_DAY = 9

    tasks = []
    for cls, subjs in class_subjects_map.items():
        for code, name, tid, pw, room, *_ in subjs:
            if pw > 0:
                tasks.append((cls, code, name, pw, room, tid))
    tasks.sort(key=lambda x: -x[3])

    remaining = {(t[0], t[1]): t[3] for t in tasks}

    for _ in range(25000):
        placed_any = False
        for cls, code, name, pw, room, tid in tasks:
            if remaining.get((cls, code), 0) <= 0:
                continue
            days_ord = sorted(range(1,6), key=lambda d: (
                subj_day_placed[(cls,code,d)],
                class_day_load[(cls,d)],
                teacher_day_load[(tid,d)],
            ))
            for d in days_ord:
                if class_day_load[(cls,d)]   >= MAX_PER_DAY:    continue
                if teacher_day_load[(tid,d)] >= MAX_TEACHER_DAY: continue
                if subj_day_placed[(cls,code,d)] >= 3:           continue  # allow up to 3/day to avoid deadlock
                for p in PERIOD_SNS:
                    if slots[cls][d][p] is not None:      continue
                    if (tid, d, p) in teacher_busy:        continue
                    pidx = PERIOD_SNS.index(p)
                    if pidx > 0:
                        prev = PERIOD_SNS[pidx-1]
                        if slots[cls][d][prev] and slots[cls][d][prev][0] == code:
                            continue
                    slots[cls][d][p] = (code, name, tid, room)
                    teacher_busy.add((tid, d, p))
                    class_day_load[(cls,d)]        += 1
                    teacher_day_load[(tid,d)]      += 1
                    subj_day_placed[(cls,code,d)]  += 1
                    remaining[(cls,code)]          -= 1
                    placed_any = True
                    break
                else:
                    continue
                break
        if not placed_any:
            break

    conflicts = {k: v for k, v in remaining.items() if v > 0}

    # Check teacher double-bookings
    tc = Counter()
    for cls in all_classes:
        for d in range(1,6):
            for p in PERIOD_SNS:
                e = slots[cls][d][p]
                if e:
                    tc[(e[2], d, p)] += 1
    double_booked = {k: v for k, v in tc.items() if v > 1}

    return slots, conflicts, double_booked