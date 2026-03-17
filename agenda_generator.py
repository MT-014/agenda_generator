import datetime
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, PatternFill


EVENT_TEXT = """時間：09:00~09:30，內容：報到，講者：無
時間：09:30~09:50，內容：開場致詞，講者：林院長
時間：09:50~10:20，內容：5G 專網與企業數位轉型的實踐之路，講者：張教授
時間：10:20~10:50，內容：AI 驅動的智慧工廠無線網路架構設計，講者：李教授
時間：10:50~11:10，內容：Break，講者：無
時間：11:10~11:40，內容：Open RAN 生態系統的發展與挑戰，講者：研究團隊
時間：11:40~12:10，內容：雲原生架構在 5G 核心網路中的應用，講者：研究團隊
時間：12:10~13:30，內容：Lunch，講者：無
時間：13:30~14:00，內容：毫米波通訊技術與室內定位整合應用，講者：研究團隊
時間：14:00~14:30，內容：網路切片技術於醫療場域的實證研究，講者：胡教授
時間：14:30~14:50，內容：Break，講者：無
時間：14:50~15:30，內容：O-RAN 近即時控制器 xApp 開發實戰，講者：研究團隊
時間：15:30~16:00，內容：綜合座談與交流，講者：研究團隊
時間：16:00~16:20，內容：Break，講者：無
時間：16:20~17:00，內容：Energy-Efficient Resource Allocation in O-RAN Architecture，講者：賴博士
時間：17:00~17:40，內容：Deep Reinforcement Learning for Network Slicing Optimization，講者：賴博士
時間：17:40~18:10，內容：Dinner，講者：無
時間：18:10~18:50，內容：Federated Learning Approaches for Privacy-Preserving 6G Networks，講者：陳教授
時間：18:50~19:30，內容：Digital Twin-Enabled Intelligent RAN Management，講者：陳教授
時間：19:30~20:00，內容：Panel Discussion and Closing Remarks，講者：研究團隊"""


def parse_events(text):
    events = []
    for line in text.strip().splitlines():
        if not line.strip():
            continue
        parts = line.split('，')
        if len(parts) < 3:
            continue
        time_part = parts[0].replace('時間：', '').strip()
        content_part = parts[1].replace('內容：', '').strip()
        speaker_part = parts[2].replace('講者：', '').strip()
        if '~' not in time_part:
            continue
        start_str, end_str = time_part.split('~')
        start = datetime.datetime.strptime(start_str.strip(), '%H:%M')
        end = datetime.datetime.strptime(end_str.strip(), '%H:%M')
        events.append({
            'start': start,
            'end': end,
            'title': content_part,
            'speaker': speaker_part,
        })
    return events


def build_timetable(events, step_minutes=10):
    if not events:
        return [], []
    min_start = min(e['start'] for e in events)
    max_end = max(e['end'] for e in events)
    # normalize all dates to same day
    timeline = []
    current = min_start
    while current < max_end:
        timeline.append(current)
        current = current + datetime.timedelta(minutes=step_minutes)
    return timeline


def format_title_cell(event):
    return f"{event['title']}\n{event['speaker']}"


def generate_excel(events, output_file='timetable.xlsx', conflict_output=True):
    timeline = build_timetable(events, step_minutes=10)
    if not timeline:
        raise ValueError('No events to schedule.')

    # map row index to event(s)
    slot_events = defaultdict(list)
    event_rows = []
    row_by_event = {}
    for i, slot in enumerate(timeline):
        slot_end = slot + datetime.timedelta(minutes=10)
        for ev in events:
            if ev['start'] < slot_end and ev['end'] > slot:
                slot_events[i].append(ev)

    # conflict detection
    conflicts = []
    for i, evs in slot_events.items():
        if len(evs) > 1:
            for e in evs:
                if e not in conflicts:
                    conflicts.append(e)
    if conflicts and conflict_output:
        print('⚠️ 時間衝突檢查：發現同時段衝突')
        for ev in conflicts:
            print(f"衝突：{ev['start'].strftime('%H:%M')}~{ev['end'].strftime('%H:%M')} 內容: {ev['title']} 講者: {ev['speaker']}")

    wb = Workbook()
    ws = wb.active
    ws.title = 'Timetable'

    ws['A1'] = '時間'
    ws['B1'] = '課程 / 老師'

    thin = Side(border_style='thin', color='000000')
    border = Border(top=thin, left=thin, right=thin, bottom=thin)
    center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)

    for idx, slot in enumerate(timeline, start=2):
        ws.row_dimensions[idx].height = 24
        ws.cell(row=idx, column=1, value=slot.strftime('%H:%M'))
        ws.cell(row=idx, column=1).alignment = center_align
        ws.cell(row=idx, column=1).border = border

    # Place events and merge multi-slot events
    placed = set()
    for ev in events:
        start_idx = None
        end_idx = None
        for i, slot in enumerate(timeline):
            slot_end = slot + datetime.timedelta(minutes=10)
            if ev['start'] < slot_end and ev['end'] > slot:
                if start_idx is None:
                    start_idx = i
                end_idx = i
        if start_idx is None:
            continue
        row1 = 2 + start_idx
        row2 = 2 + end_idx
        content = format_title_cell(ev)
        if row1 == row2:
            ws.cell(row=row1, column=2, value=content)
            ws.cell(row=row1, column=2).alignment = center_align
            ws.cell(row=row1, column=2).border = border
        else:
            ws.merge_cells(start_row=row1, start_column=2, end_row=row2, end_column=2)
            ws.cell(row=row1, column=2, value=content)
            ws.cell(row=row1, column=2).alignment = center_align
            # apply borders to merged area
            for r in range(row1, row2 + 1):
                ws.cell(row=r, column=2).border = border

        row_by_event[(ev['start'], ev['end'], ev['title'])] = (row1, row2)

    # fill cells and border for all time slots in column B
    for idx, slot in enumerate(timeline, start=2):
        cell = ws.cell(row=idx, column=2)
        cell.alignment = center_align
        cell.border = border

    # color conflicts red in overlapping slots
    red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    if conflicts:
        for i, evs in slot_events.items():
            if len(evs) > 1:
                row = 2 + i
                ws.cell(row=row, column=2).fill = red_fill

    ws.column_dimensions['A'].width = 11
    ws.column_dimensions['B'].width = 40

    wb.save(output_file)
    # also save agenda.xlsx for compatibility
    try:
        wb.save('agenda.xlsx')
    except Exception:
        pass
    print(f'✅ 已輸出 {output_file}。')
    print('✅ 也嘗試輸出 agenda.xlsx。')


def main():
    events = parse_events(EVENT_TEXT)
    generate_excel(events, output_file='timetable.xlsx')


if __name__ == '__main__':
    main()
