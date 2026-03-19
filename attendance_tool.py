"""
考勤数据处理工具
将原始考勤机数据清洗整理到目标模板表
工作时间：09:00-18:00，午休12:00-13:00，每日实际工时8小时
"""

import re
import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime, date, time, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import calendar


# ─────────────────────────────────────────────
# 核心解析逻辑
# ─────────────────────────────────────────────

LUNCH_START = time(12, 0)
LUNCH_END = time(13, 0)
WORK_START = time(9, 0)
WORK_END = time(18, 0)


def parse_time(s):
    """从 'HH:MM' 字符串解析为 time 对象，失败返回 None"""
    s = s.strip()
    m = re.match(r'^(\d{1,2}):(\d{2})$', s)
    if m:
        return time(int(m.group(1)), int(m.group(2)))
    return None


def calc_leave_hours(start_str, end_str):
    """
    计算请假小时数，跨12:00-13:00午休段则减去1小时。
    start_str/end_str 格式: 'HH:MM'
    """
    t_start = parse_time(start_str)
    t_end = parse_time(end_str)
    if t_start is None or t_end is None:
        return 0.0

    # 转为分钟计算
    def to_minutes(t):
        return t.hour * 60 + t.minute

    total = (to_minutes(t_end) - to_minutes(t_start)) / 60.0
    if total <= 0:
        return 0.0

    # 扣除午休重叠部分
    lunch_s = to_minutes(LUNCH_START)
    lunch_e = to_minutes(LUNCH_END)
    s_min = to_minutes(t_start)
    e_min = to_minutes(t_end)

    overlap_start = max(s_min, lunch_s)
    overlap_end = min(e_min, lunch_e)
    if overlap_end > overlap_start:
        total -= (overlap_end - overlap_start) / 60.0

    return round(max(total, 0.0), 2)


def parse_day_record(raw):
    """
    解析单天打卡原始字符串，返回:
    {
        'status': '√'|'迟'|'假'|'年'|'旷'|'缺'|'',
        'late_minutes': int,         # 迟到分钟数
        'leave_type': str,           # '事假'|'年假'|''
        'leave_hours': float,        # 请假小时数
        'clock_in': str,             # 上班打卡时间字符串
        'clock_out': str,            # 下班打卡时间字符串
        'missing_in': bool,          # 上班缺卡
        'missing_out': bool,         # 下班缺卡
        'is_rest': bool,             # 是否休息日
        'no_data': bool,             # 无数据（未入职/已离职）
    }
    """
    result = {
        'status': '',
        'late_minutes': 0,
        'early_minutes': 0,
        'leave_type': '',
        'leave_hours': 0.0,
        'leave_start_str': '',
        'leave_end_str': '',
        'clock_in': '',
        'clock_out': '',
        'missing_in': False,
        'missing_out': False,
        'is_rest': False,
        'no_data': False,
        'note': '',   # 异常备注（需人工核对的情况）
    }

    if not raw or str(raw).strip() in ['-', '', 'None']:
        result['no_data'] = True
        return result

    raw = str(raw).strip()

    # 休息日
    if '休息' in raw:
        result['is_rest'] = True
        return result

    # 离职后
    if '离职后' in raw:
        result['no_data'] = True
        return result

    # 分离主记录和补充记录（分号分隔）
    parts = raw.split(';')
    main_part = parts[0].strip()
    supplement = parts[1].strip() if len(parts) > 1 else ''

    # 解析主记录：格式 "状态(时间),状态(时间)"
    main_items = main_part.split(',')
    in_status = main_items[0].strip() if len(main_items) > 0 else ''
    out_status = main_items[1].strip() if len(main_items) > 1 else ''

    # 提取打卡时间
    def extract_time(s):
        m = re.search(r'\((\d{1,2}:\d{2})\)', s)
        return m.group(1) if m else ''

    result['clock_in'] = extract_time(in_status)
    result['clock_out'] = extract_time(out_status)

    # 处理补充记录（请假类型）
    # 格式：事假(09:00-18:00) 或多段 事假(09:00-13:00,13:00-18:00)
    leave_type_match = re.search(r'(事假|年假|病假|调休)', supplement)
    if leave_type_match:
        leave_type = leave_type_match.group(1)
        time_ranges = re.findall(r'(\d{1,2}:\d{2})-(\d{1,2}:\d{2})', supplement)
        if time_ranges:
            total_hours = sum(calc_leave_hours(s, e) for s, e in time_ranges)
            result['leave_type'] = leave_type
            result['leave_hours'] = total_hours
            result['leave_start_str'] = time_ranges[0][0]   # 第一段起始
            result['leave_end_str'] = time_ranges[-1][1]    # 最后段结束
            result['status'] = '年' if leave_type == '年假' else '假'
            return result

    # 判断上班打卡状态
    if '迟到' in in_status:
        m = re.search(r'迟到(\d+)分钟', in_status)
        result['late_minutes'] = int(m.group(1)) if m else 0
        result['missing_in'] = False
    elif '缺卡' in in_status or '缺勤' in in_status:
        result['missing_in'] = True
    elif '请假' in in_status:
        result['missing_in'] = True  # 请假未打卡
    # 正常 → missing_in = False

    # 判断下班打卡状态
    if '缺卡' in out_status or '缺勤' in out_status:
        result['missing_out'] = True
    elif '请假' in out_status:
        result['missing_out'] = True

    # 检查是否全天缺勤（旷工）
    if ('缺勤' in in_status and '缺勤' in out_status) and not supplement:
        result['status'] = '旷'
        return result

    # 有补卡/新记录但不是请假
    new_record = re.search(r'(新记录|补卡)\((\d{1,2}:\d{2})-(\d{1,2}:\d{2})\)', supplement)
    if new_record:
        # 补卡了，视为正常出勤
        if result['late_minutes'] > 0:
            result['status'] = '迟'
        else:
            result['status'] = '√'
        return result

    # 综合判断最终状态
    if result['late_minutes'] > 0:
        result['status'] = '迟'
    elif result['missing_in'] and result['missing_out']:
        result['status'] = '旷'  # 两次缺卡 = 旷工
        # 若某个缺卡含有打卡时间（机器有记录但标记异常），加备注提醒
        extra = []
        if result['clock_in']:
            extra.append(f"上班打卡{result['clock_in']}")
        if result['clock_out']:
            extra.append(f"下班打卡{result['clock_out']}")
        if extra:
            result['note'] = f"缺卡含打卡记录({'、'.join(extra)})，已按旷工处理，请核对"
    elif result['missing_in'] or result['missing_out']:
        result['status'] = '缺'
    elif result['clock_in'] and result['clock_out']:
        t_in = parse_time(result['clock_in'])
        t_out = parse_time(result['clock_out'])
        if t_in and t_out:
            if t_out < WORK_END:
                # 早退检测：下班打卡 < 18:00，不管几分钟都标记'早'
                work_end_min = WORK_END.hour * 60 + WORK_END.minute
                t_out_min = t_out.hour * 60 + t_out.minute
                result['early_minutes'] = work_end_min - t_out_min
                result['status'] = '早'
            else:
                result['status'] = '√'
        else:
            result['status'] = '√'
    else:
        # 无法识别的格式：不强制处理，标记为'?'供人工核对
        result['status'] = '?'
        result['note'] = f"无法识别的打卡格式，请人工核对，原始内容：{raw[:100]}"

    return result


def get_am_pm_status(parsed):
    """
    根据解析结果返回 (上午状态, 下午状态)
    - 缺卡：上班缺卡→上午缺，下班缺卡→下午缺
    - 请假：根据时段判断上午/下午
    - 迟到：上午迟，下午√
    - 旷工：上午旷，下午旷
    - 正常：上午√，下午√
    """
    if parsed['is_rest'] or parsed['no_data']:
        return ('', '')
    status = parsed['status']
    if status == '旷':
        return ('旷', '旷')
    if status == '迟':
        return ('迟', '√')
    if status in ('假', '年'):
        mark = status
        ls = parse_time(parsed['leave_start_str'])
        le = parse_time(parsed['leave_end_str'])
        # 上午：请假时间覆盖了 09:00-12:00 段
        am = mark if (ls is not None and ls < time(12, 0)) else '√'
        # 下午：请假时间覆盖了 13:00-18:00 段
        pm = mark if (le is not None and le > time(13, 0)) else '√'
        return (am, pm)
    if status == '缺':
        am = '缺' if parsed['missing_in'] else '√'
        pm = '缺' if parsed['missing_out'] else '√'
        return (am, pm)
    if status == '早':
        return ('√', '早')
    if status == '√':
        return ('√', '√')
    if status == '?':
        return ('?', '?')
    return ('', '')


def is_working_day(d, rest_days=None):
    """判断是否为工作日（周一到周五）"""
    return d.weekday() < 5  # 0=周一, 4=周五


def get_required_days(year, month, join_date, resign_date):
    """
    计算员工当月应出勤天数
    join_date/resign_date: date对象或None
    """
    _, days_in_month = calendar.monthrange(year, month)
    count = 0
    for day in range(1, days_in_month + 1):
        d = date(year, month, day)
        # 检查是否在职
        if join_date and d < join_date:
            continue
        if resign_date and d > resign_date:
            continue
        if is_working_day(d):
            count += 1
    return count


# ─────────────────────────────────────────────
# Excel 读写逻辑
# ─────────────────────────────────────────────

# 输出表列位置常量
# A: 序号  B: 主体  C: 姓名  D: 上午/下午标签  E起: 日期  日期后: 统计
COL_SEQ = 1
COL_ENTITY = 2    # B: 主体（合同公司）
COL_NAME = 3      # C: 姓名
COL_LABEL = 4     # D: 上午 / 下午
COL_DAY_START = 5 # E: 第1天

DATA_START_ROW = 3  # 员工数据从第3行开始（第1行标题，第2行列头）

WEEKDAY_CN = ['一', '二', '三', '四', '五', '六', '日']

# 统计列标题（与模板对齐，共12列）
# 出缺勤统计组（6列）：正常 未打卡 迟到 年假(h) 事假(h) 旷工
# 汇总组（6列）：出勤天数 请假小时 请假折算 实际出勤 未出勤 应出勤
STAT_HEADERS = ['正常出勤天数', '非正常出勤天数', '上班未打卡', '下班未打卡', '迟到次数',
                '年假(小时)', '事假(小时)', '旷工', '请假小时', '请假折算',
                '实际出勤天数', '未出勤天数', '应出勤天数', '备注']

EXCEPT_HEADERS = ['序号', '姓名', '部门', '状态', '日期', '类型', '时间(分钟)', '扣款(元)', '备注']


def _detect_columns(header_row):
    """
    从原始考勤表的列头行自动识别各字段列索引。
    header_row: tuple，原始表第2行（索引1）的值列表。
    返回 dict，key 为字段名，value 为 0-based 列索引。
    """
    # 关键字映射：字段名 -> 匹配关键字列表（命中任意一个即可）
    KEYWORDS = {
        'name':   ['姓名'],
        'dept':   ['部门'],
        'entity': ['合同公司', '主体', '公司'],
        'status': ['员工状态', '在职状态', '状态'],
        'join':   ['入职日期', '入职'],
        'resign': ['离职日期', '离职'],
    }

    result = {}
    for field, keywords in KEYWORDS.items():
        for i, h in enumerate(header_row):
            if h is None:
                continue
            h_str = str(h).strip()
            if any(kw in h_str for kw in keywords):
                result[field] = i
                break

    # 姓名列通常无表头（考勤机特性），默认第0列
    if 'name' not in result:
        result['name'] = 0

    # 必须字段校验
    for required in ('dept', 'join'):
        if required not in result:
            raise ValueError(f"原始考勤表中未找到「{'部门' if required=='dept' else '入职日期'}」列，"
                             f"请确认表头行格式")

    # 日期列：搜索 YYYY-MM-DD 格式
    for i, h in enumerate(header_row):
        if h and re.match(r'^\d{4}-\d{2}-\d{2}', str(h)):
            result['day_start'] = i
            break

    return result


def _make_style():
    """常用样式"""
    header_fill = PatternFill("solid", fgColor="4472C4")
    header_font = Font(bold=True, color="FFFFFF", name="微软雅黑", size=10)
    date_fill_weekend = PatternFill("solid", fgColor="FFE699")
    thin = Side(style='thin', color='BFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center')
    return header_fill, header_font, date_fill_weekend, border, center


def process_attendance(raw_file, output_file, progress_cb=None):
    """
    主处理函数（从零创建输出文件，输出格式内置，无需模板表）
    progress_cb(current, total, message) 用于更新进度
    """
    # ── 读取原始考勤表（不用 read_only，避免合并单元格导致列数据丢失）──
    wb_raw = openpyxl.load_workbook(raw_file, data_only=True)
    ws_raw = wb_raw.worksheets[0]
    raw_rows = list(ws_raw.iter_rows(values_only=True))

    # ── 自动探测表头行（找到包含日期列的那行）──
    header_row_idx = None
    for i, row in enumerate(raw_rows):
        if any(cell and re.match(r'^\d{4}-\d{2}-\d{2}', str(cell)) for cell in row):
            header_row_idx = i
            break
    if header_row_idx is None:
        raise ValueError("原始考勤表中找不到日期列（格式应为 YYYY-MM-DD），请确认文件格式")

    raw_header = raw_rows[header_row_idx]
    employees = raw_rows[header_row_idx + 1:]

    # ── 自动识别列索引 ──
    cols = _detect_columns(raw_header)
    IDX_NAME   = cols['name']
    IDX_DEPT   = cols['dept']
    IDX_ENTITY = cols.get('entity', None)
    IDX_STATUS = cols.get('status', None)
    IDX_JOIN   = cols['join']
    IDX_RESIGN = cols.get('resign', None)
    raw_day_col_start = cols['day_start']

    first_date_str = str(raw_header[raw_day_col_start]).split(' ')[0]
    year = int(first_date_str[:4])
    month = int(first_date_str[5:7])
    _, days_in_month = calendar.monthrange(year, month)

    # ── 动态列位置（根据当月天数）──
    # A=序号 B=主体 C=姓名 D=上午/下午 E起=日期
    col_day_start = COL_DAY_START      # = 5
    col_stats_start = col_day_start + days_in_month  # 统计列紧跟日期列

    # ── 创建新工作簿 ──
    wb_out = openpyxl.Workbook()
    ws_stat = wb_out.active
    ws_stat.title = f"{year}年{month:02d}月考勤统计"
    ws_except = wb_out.create_sheet("异常统计")

    header_fill, header_font, date_fill_wk, border, center = _make_style()
    thin = Side(style='thin', color='BFBFBF')
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    total_cols = col_stats_start + len(STAT_HEADERS) - 1

    # ── 第1行：标题 ──
    ws_stat.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    title_cell = ws_stat.cell(row=1, column=1, value=f"{year}年{month:02d}月 考勤统计表")
    title_cell.font = Font(bold=True, size=14, name="微软雅黑")
    title_cell.alignment = Alignment(horizontal='center', vertical='center')
    ws_stat.row_dimensions[1].height = 30

    # ── 第2行：列头 ──
    for col, hdr in enumerate(['序号', '主体', '姓名', ''], start=1):
        c = ws_stat.cell(row=2, column=col, value=hdr)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center
        c.border = bdr

    for day in range(1, days_in_month + 1):
        d = date(year, month, day)
        wday = WEEKDAY_CN[d.weekday()]
        col = col_day_start + (day - 1)
        c = ws_stat.cell(row=2, column=col, value=f"{day}\n({wday})")
        c.font = Font(bold=True, size=9, name="微软雅黑",
                      color="FFFFFF" if d.weekday() < 5 else "CC0000")
        c.fill = header_fill if d.weekday() < 5 else PatternFill("solid", fgColor="C55A11")
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = bdr
        ws_stat.column_dimensions[get_column_letter(col)].width = 5

    # 绿色8列：正常/非正常出勤、上下班未打卡、迟到、年假、事假、旷工
    # 橙色5列：请假小时、请假折算、实际出勤、未出勤、应出勤；灰色1列：备注
    stat_fills = ([PatternFill("solid", fgColor="70AD47")] * 8 +
                  [PatternFill("solid", fgColor="ED7D31")] * 5 +
                  [PatternFill("solid", fgColor="BFBFBF")] * 1)
    for i, hdr in enumerate(STAT_HEADERS):
        col = col_stats_start + i
        c = ws_stat.cell(row=2, column=col, value=hdr)
        c.font = header_font
        c.fill = stat_fills[i]
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = bdr
        ws_stat.column_dimensions[get_column_letter(col)].width = 30 if hdr == '备注' else 10

    ws_stat.row_dimensions[2].height = 36
    ws_stat.column_dimensions['A'].width = 5
    ws_stat.column_dimensions['B'].width = 14
    ws_stat.column_dimensions['C'].width = 12
    ws_stat.column_dimensions['D'].width = 6
    ws_stat.freeze_panes = 'E3'

    # ── 预计算公司本月应出勤天数（全员统一）──
    # 扫描所有员工，凡标记为"休息"的日期纳入休息日集合
    rest_day_set = set()
    for emp in employees:
        if not emp[IDX_NAME]:
            continue
        for day_offset in range(days_in_month):
            col = raw_day_col_start + day_offset
            raw_val = emp[col] if col < len(emp) else None
            p = parse_day_record(raw_val)
            if p['is_rest']:
                rest_day_set.add(day_offset + 1)
    company_required_days = days_in_month - len(rest_day_set)

    # ── 逐员工处理 ──
    total = len(employees)
    exception_rows = []
    emp_written = 0

    for emp_idx, emp in enumerate(employees):
        name = emp[IDX_NAME]
        dept = emp[IDX_DEPT]
        emp_status = str(emp[IDX_STATUS]) if IDX_STATUS is not None and IDX_STATUS < len(emp) and emp[IDX_STATUS] else ''

        if progress_cb:
            progress_cb(emp_idx + 1, total, f"正在处理：{name}")

        if not name:
            continue

        def _parse_date_field(val):
            if isinstance(val, datetime): return val.date()
            if isinstance(val, date): return val
            if isinstance(val, str) and val.strip() not in ['-', '', 'None']:
                try: return datetime.strptime(val.strip()[:10], '%Y-%m-%d').date()
                except: pass
            return None

        entity = str(emp[IDX_ENTITY]) if IDX_ENTITY is not None and IDX_ENTITY < len(emp) and emp[IDX_ENTITY] else ''
        raw_join = emp[IDX_JOIN]
        raw_resign = emp[IDX_RESIGN] if IDX_RESIGN is not None and IDX_RESIGN < len(emp) else None
        join_date = _parse_date_field(raw_join)
        resign_date = _parse_date_field(raw_resign)

        cnt_normal = cnt_late = cnt_missing_in = cnt_missing_out = cnt_absent = 0
        personal_leave_h = annual_leave_h = 0.0
        partial_work_h = 0.0   # 请假天剩余工时累计（用于非正常出勤天数）
        penalty_deduction = 0.0  # 迟到/早退扣除天数累计
        cnt_late_le10 = cnt_late_10_30 = cnt_late_gt30_le60 = cnt_late_gt60 = 0
        cnt_early_le30 = cnt_early_gt30 = 0
        anomaly_notes = []  # 需人工核对的日期级异常备注
        am_statuses = {}   # day_num -> 上午状态
        pm_statuses = {}   # day_num -> 下午状态
        required_days = company_required_days

        for day_offset in range(days_in_month):
            day_num = day_offset + 1
            col_in_raw = raw_day_col_start + day_offset
            raw_val = emp[col_in_raw] if col_in_raw < len(emp) else None
            parsed = parse_day_record(raw_val)
            status = parsed['status']
            am, pm = get_am_pm_status(parsed)
            am_statuses[day_num] = am
            pm_statuses[day_num] = pm

            if status == '√':
                cnt_normal += 1
            elif status == '迟':
                cnt_normal += 1
                cnt_late += 1
                lm = parsed['late_minutes']
                if lm <= 10:
                    cnt_late_le10 += 1
                elif lm <= 30:
                    cnt_late_10_30 += 1
                elif lm <= 60:
                    cnt_late_gt30_le60 += 1
                    penalty_deduction += 0.5
                else:
                    cnt_late_gt60 += 1
                    penalty_deduction += 1.0
                exception_rows.append({
                    'name': name, 'dept': dept, 'emp_status': emp_status,
                    'date': date(year, month, day_num),
                    'type': '迟到', 'minutes': parsed['late_minutes'],
                    'deduction': calc_late_deduction(parsed['late_minutes']),
                    'remark': ''
                })
                # 迟到同时下班缺卡：额外计入下班未打卡
                if parsed['missing_out']:
                    cnt_missing_out += 1
                    exception_rows.append({
                        'name': name, 'dept': dept, 'emp_status': emp_status,
                        'date': date(year, month, day_num),
                        'type': '下班未打卡', 'minutes': 0, 'deduction': 30, 'remark': ''
                    })
            elif status == '早':
                cnt_normal += 1
                em = parsed['early_minutes']
                if em <= 30:
                    cnt_early_le30 += 1
                else:
                    cnt_early_gt30 += 1
                    penalty_deduction += 0.5
                if em > 30:
                    exception_rows.append({
                        'name': name, 'dept': dept, 'emp_status': emp_status,
                        'date': date(year, month, day_num),
                        'type': '早退', 'minutes': em,
                        'deduction': 0, 'remark': ''
                    })
            elif status == '缺':
                cnt_normal += 1  # 单次缺卡 = 正常出勤
                if parsed['missing_in']:
                    cnt_missing_in += 1
                    miss_type = '上班未打卡'
                else:
                    cnt_missing_out += 1
                    miss_type = '下班未打卡'
                exception_rows.append({
                    'name': name, 'dept': dept, 'emp_status': emp_status,
                    'date': date(year, month, day_num),
                    'type': miss_type, 'minutes': 0, 'deduction': 30, 'remark': ''
                })
            elif status == '旷':
                cnt_absent += 1
                if parsed['note']:
                    anomaly_notes.append(f"{month}/{day_num}: {parsed['note']}")
                exception_rows.append({
                    'name': name, 'dept': dept, 'emp_status': emp_status,
                    'date': date(year, month, day_num),
                    'type': '旷工', 'minutes': 480, 'deduction': 0,
                    'remark': parsed['note']
                })
            elif status in ('假', '年'):
                if parsed['leave_type'] == '年假':
                    annual_leave_h += parsed['leave_hours']
                else:
                    personal_leave_h += parsed['leave_hours']
                # 累计请假天剩余工时（用于非正常出勤天数）
                partial_work_h += max(8 - parsed['leave_hours'], 0)
            elif status == '?':
                # 无法识别的格式：不计入任何统计，仅记录备注供人工核对
                anomaly_notes.append(f"{month}/{day_num}: {parsed['note']}")

        partial_days = round(partial_work_h / 8, 2)
        leave_total_h = personal_leave_h + annual_leave_h
        leave_days = round(leave_total_h / 8, 2)
        actual_days = round(
            cnt_normal + partial_days + annual_leave_h / 8 - cnt_absent * 1.5 - penalty_deduction, 2)
        absent_days = round(max(required_days - actual_days, 0), 2)

        # 构建备注字符串
        remark_parts = []
        if cnt_late_le10 > 0:
            remark_parts.append(f"迟到≤10min×{cnt_late_le10}次")
        if cnt_late_10_30 > 0:
            remark_parts.append(f"迟到10-30min×{cnt_late_10_30}次")
        if cnt_late_gt30_le60 > 0:
            remark_parts.append(f"迟到30-60min×{cnt_late_gt30_le60}次(-{cnt_late_gt30_le60 * 0.5:.1f}天)")
        if cnt_late_gt60 > 0:
            remark_parts.append(f"迟到>60min×{cnt_late_gt60}次(-{cnt_late_gt60 * 1.0:.1f}天)")
        if cnt_early_le30 > 0:
            remark_parts.append(f"早退≤30min×{cnt_early_le30}次")
        if cnt_early_gt30 > 0:
            remark_parts.append(f"早退>30min×{cnt_early_gt30}次(-{cnt_early_gt30 * 0.5:.1f}天)")
        if cnt_absent > 0:
            remark_parts.append(f"旷工×{cnt_absent}次(-{cnt_absent * 1.5:.1f}天)")
        remark_str = '; '.join(remark_parts)
        if anomaly_notes:
            warning = '⚠请核对: ' + '; '.join(anomaly_notes)
            remark_str = (remark_str + '\n' + warning) if remark_str else warning

        # ── 写入两行（上午 + 下午）──
        emp_written += 1
        row_am = DATA_START_ROW + (emp_written - 1) * 2
        row_pm = row_am + 1
        row_fill = PatternFill("solid", fgColor="F2F2F2") if emp_written % 2 == 0 else None

        # 序号/主体/姓名（上午行，合并到下午行）
        for col, val in [(COL_SEQ, emp_written), (COL_ENTITY, entity), (COL_NAME, name)]:
            ws_stat.merge_cells(start_row=row_am, start_column=col,
                                end_row=row_pm, end_column=col)
            c = ws_stat.cell(row=row_am, column=col, value=val)
            c.alignment = Alignment(horizontal='center', vertical='center')
            c.border = bdr
            if row_fill:
                c.fill = row_fill

        # 上午/下午标签
        for r, label in [(row_am, '上午'), (row_pm, '下午')]:
            c = ws_stat.cell(row=r, column=COL_LABEL, value=label)
            c.alignment = center
            c.border = bdr
            if row_fill:
                c.fill = row_fill

        # 每天上午/下午状态
        for day_num in range(1, days_in_month + 1):
            col = col_day_start + (day_num - 1)
            d = date(year, month, day_num)
            is_wk = d.weekday() >= 5
            wk_fill = PatternFill("solid", fgColor="FFF2CC")

            for r, s in [(row_am, am_statuses[day_num]), (row_pm, pm_statuses[day_num])]:
                c = ws_stat.cell(row=r, column=col, value=s if s else None)
                c.alignment = center
                c.border = bdr
                if s == '迟':
                    c.fill = PatternFill("solid", fgColor="FFD966")
                elif s == '早':
                    c.fill = PatternFill("solid", fgColor="FFA500")
                elif s == '缺':
                    c.fill = PatternFill("solid", fgColor="FF9999")
                elif s == '旷':
                    c.fill = PatternFill("solid", fgColor="FF0000")
                    c.font = Font(color="FFFFFF", bold=True)
                elif s in ('假', '年'):
                    c.fill = PatternFill("solid", fgColor="BDD7EE")
                elif s == '?':
                    c.fill = PatternFill("solid", fgColor="CC66FF")
                    c.font = Font(color="FFFFFF", bold=True)
                elif is_wk:
                    c.fill = wk_fill
                elif row_fill:
                    c.fill = row_fill

        # 统计数据：合并上午+下午两行（14列）
        # 正常出勤 非正常出勤 上班未打卡 下班未打卡 迟到 年假(h) 事假(h) 旷工 请假小时 请假折算 实际出勤 未出勤 应出勤 备注
        stats = [cnt_normal, partial_days, cnt_missing_in, cnt_missing_out, cnt_late,
                 annual_leave_h, personal_leave_h, cnt_absent,
                 leave_total_h, leave_days, actual_days, absent_days, required_days,
                 remark_str]
        for i, val in enumerate(stats):
            col = col_stats_start + i
            ws_stat.merge_cells(start_row=row_am, start_column=col,
                                end_row=row_pm, end_column=col)
            c = ws_stat.cell(row=row_am, column=col, value=val)
            if i == len(stats) - 1:  # 备注列：左对齐+自动换行
                c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            else:
                c.alignment = center
            c.border = bdr
            if row_fill:
                c.fill = row_fill

    # ── 写异常统计 Sheet ──
    for col, hdr in enumerate(EXCEPT_HEADERS, start=1):
        c = ws_except.cell(row=1, column=col, value=hdr)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center
        c.border = bdr
        ws_except.column_dimensions[get_column_letter(col)].width = 14

    for i, exc in enumerate(exception_rows):
        r = i + 2
        vals = [i+1, exc['name'], exc['dept'], exc['emp_status'],
                exc['date'], exc['type'], exc['minutes'],
                exc['deduction'], exc['remark']]
        for col, val in enumerate(vals, start=1):
            c = ws_except.cell(row=r, column=col, value=val)
            c.alignment = Alignment(horizontal='center', vertical='center')
            c.border = bdr
            if col == 5 and isinstance(val, date):
                c.number_format = 'YYYY-MM-DD'

    wb_raw.close()
    wb_out.save(output_file)
    wb_out.close()

    if progress_cb:
        progress_cb(total, total, "完成！")

    return emp_written, len(exception_rows)


def calc_late_deduction(minutes):
    """根据迟到分钟数计算扣款金额"""
    if minutes <= 0:
        return 0
    elif minutes <= 10:
        return minutes * 1  # 每分钟1元（待确认）
    elif minutes <= 30:
        return 30
    elif minutes <= 60:
        return 0  # 按半天缺勤处理，扣款另计
    else:
        return 0  # 按全天缺勤处理


# ─────────────────────────────────────────────
# GUI 界面
# ─────────────────────────────────────────────

class AttendanceApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("考勤数据处理工具")
        self.geometry("600x420")
        self.resizable(False, False)
        self.configure(bg="#f5f5f5")

        # 默认路径（工作目录）
        default_dir = os.path.dirname(os.path.abspath(__file__))
        self.raw_path = tk.StringVar(value=os.path.join(default_dir, "原始考勤表.xlsx"))
        self.out_path = tk.StringVar(value=default_dir)

        self._build_ui()

    def _build_ui(self):
        pad = dict(padx=16, pady=6)

        # 标题
        title = tk.Label(self, text="考勤数据处理工具", font=("微软雅黑", 16, "bold"),
                         bg="#f5f5f5", fg="#333")
        title.pack(pady=(20, 10))

        # 文件选择框
        frame = tk.LabelFrame(self, text="文件设置", font=("微软雅黑", 10),
                               bg="#f5f5f5", padx=10, pady=8)
        frame.pack(fill="x", padx=20, pady=6)

        self._file_row(frame, "原始考勤表：", self.raw_path, "xlsx", 0)
        self._file_row(frame, "输出文件夹：", self.out_path, "dir", 1)

        # 生成按钮
        self.btn_run = tk.Button(self, text="▶  开始生成考勤统计",
                                 font=("微软雅黑", 12, "bold"),
                                 bg="#1976D2", fg="white", activebackground="#1565C0",
                                 relief="flat", padx=20, pady=10,
                                 command=self._run)
        self.btn_run.pack(pady=14)

        # 进度条
        self.progress = ttk.Progressbar(self, length=540, mode="determinate")
        self.progress.pack(padx=30)

        # 状态标签
        self.lbl_status = tk.Label(self, text="就绪", font=("微软雅黑", 9),
                                   bg="#f5f5f5", fg="#666")
        self.lbl_status.pack(pady=4)

        # 打开结果按钮（初始隐藏）
        self.btn_open = tk.Button(self, text="📂  打开结果文件",
                                  font=("微软雅黑", 10),
                                  bg="#388E3C", fg="white", activebackground="#2E7D32",
                                  relief="flat", padx=16, pady=8,
                                  command=self._open_result)
        # 不先pack，完成后再显示

    def _file_row(self, parent, label, var, mode, row):
        tk.Label(parent, text=label, font=("微软雅黑", 9), bg="#f5f5f5",
                 width=10, anchor="e").grid(row=row, column=0, pady=4, padx=4)
        tk.Entry(parent, textvariable=var, width=44,
                 font=("微软雅黑", 9)).grid(row=row, column=1, pady=4)

        if mode == "dir":
            cmd = lambda v=var: self._choose_dir(v)
        elif mode == "save":
            cmd = lambda v=var: self._choose_save(v)
        else:
            cmd = lambda v=var: self._choose_file(v)

        tk.Button(parent, text="浏览", font=("微软雅黑", 9),
                  command=cmd, width=5).grid(row=row, column=2, pady=4, padx=4)

    def _choose_dir(self, var):
        path = filedialog.askdirectory()
        if path:
            var.set(path)

    def _choose_file(self, var):
        path = filedialog.askopenfilename(
            filetypes=[("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")])
        if path:
            var.set(path)

    def _choose_save(self, var):
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx")])
        if path:
            var.set(path)

    def _run(self):
        raw = self.raw_path.get().strip()
        out_dir = self.out_path.get().strip()

        if not os.path.exists(raw):
            messagebox.showerror("错误", f"原始考勤表不存在：\n{raw}")
            return
        if not out_dir or not os.path.isdir(out_dir):
            messagebox.showerror("错误", "请指定有效的输出文件夹")
            return

        self.btn_run.config(state="disabled")
        self.btn_open.pack_forget()
        self.progress['value'] = 0
        self.lbl_status.config(text="处理中...")

        def worker():
            try:
                def cb(current, total, msg):
                    pct = int(current / total * 100) if total > 0 else 0
                    self.after(0, lambda: self._update_progress(pct, msg))

                # 从原始表数据中提取年月，自动命名输出文件
                import openpyxl as _ox, re as _re
                _wb = _ox.load_workbook(raw, data_only=True)
                _ws = _wb.worksheets[0]
                _ym = ''
                for _row in _ws.iter_rows(values_only=True):
                    for _h in _row:
                        if _h and _re.match(r'^(\d{4})-(\d{2})-\d{2}', str(_h)):
                            _m = _re.match(r'^(\d{4})-(\d{2})', str(_h))
                            _ym = _m.group(1) + _m.group(2)
                            break
                    if _ym:
                        break
                _wb.close()
                filename = f"考勤统计_{_ym}.xlsx" if _ym else "考勤统计.xlsx"
                out = os.path.join(out_dir, filename)
                self._last_out = out

                emp_count, exc_count = process_attendance(raw, out, cb)
                self.after(0, lambda: self._on_done(emp_count, exc_count))
            except Exception as e:
                self.after(0, lambda err=e: self._on_error(err))

        threading.Thread(target=worker, daemon=True).start()

    def _update_progress(self, pct, msg):
        self.progress['value'] = pct
        self.lbl_status.config(text=msg)

    def _on_done(self, emp_count, exc_count):
        self.progress['value'] = 100
        self.lbl_status.config(
            text=f"✅ 完成！处理 {emp_count} 名员工，生成 {exc_count} 条异常记录",
            fg="#388E3C")
        self.btn_run.config(state="normal")
        self.btn_open.pack(pady=6)

    def _on_error(self, err):
        self.progress['value'] = 0
        self.lbl_status.config(text=f"❌ 错误：{err}", fg="#D32F2F")
        self.btn_run.config(state="normal")
        messagebox.showerror("处理失败", str(err))

    def _open_result(self):
        path = getattr(self, '_last_out', '')
        if path and os.path.exists(path):
            os.startfile(path)
        else:
            messagebox.showerror("错误", "结果文件不存在")


# ─────────────────────────────────────────────
# 入口
# ─────────────────────────────────────────────

if __name__ == "__main__":
    app = AttendanceApp()
    app.mainloop()
