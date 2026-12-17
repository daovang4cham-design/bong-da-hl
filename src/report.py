"""Short Vietnamese messages for Telegram."""
from src.clock import vn_number
from src.paperlog import tallies
from src.telegram_send import FOOTER

_BAND = {'cao': 'lớn', 'trung bình': 'vừa', 'thấp / khó đoán': 'nhỏ'}


def _tally_lines(rows):
    stats = tallies(rows)
    bands = stats['bands']
    return [
        f"Tổng đã theo dõi: Yes {stats['yes']}/{stats['n']}, No {stats['no']}/{stats['no_n']}.",
        (
            f"Cách biệt lớn {bands['cao'][0]}/{bands['cao'][1]}, "
            f"vừa {bands['trung bình'][0]}/{bands['trung bình'][1]}, "
            f"nhỏ {bands['thấp / khó đoán'][0]}/{bands['thấp / khó đoán'][1]}."
        ),
    ]


def _settled_lines(changed):
    if not changed:
        return []
    lines = ['Kết quả vừa chốt (90 phút, không tính hiệp phụ và luân lưu):']
    for row in changed:
        yes = 'Đúng' if row['correct'] == '1' else 'Sai'
        no = 'Đúng' if row.get('no_correct') == '1' else 'Sai'
        lines.append(f"- {row['match']} {row['score']}: chọn {row['outcome']} → {yes}. No {row.get('no_team') or '?'} → {no}.")
    return lines


def morning_message(date_label, window_label, rows, settled, bundles, skipped, combo_text, failed=None):
    lines = [f'Bản tin bóng đá {date_label} (giờ Việt Nam)', '']
    lines.extend(_settled_lines(settled))
    if settled:
        lines.append('')
    lines.extend(_tally_lines(rows))
    lines.append('')
    failed = failed or []
    if not bundles:
        if failed:
            lines.append(f'Có trận giá đội thắng từ 0,40 đến 0,60 đến {window_label}, nhưng chưa đủ số liệu để phân tích.')
        else:
            lines.append(f'Từ bây giờ đến {window_label} không có trận nào giá đội thắng từ 0,40 đến 0,60.')
        if skipped:
            names = ', '.join(f"{item['A']} – {item['B']}" for item in skipped[:12])
            lines.append(f'Các trận trong khung giờ: {names}.')
        if failed:
            lines.append('Chưa phân tích được: ' + '; '.join(f"{item['A']} – {item['B']} ({item['reason']})" for item in failed[:6]) + '.')
    else:
        lines.append(f'Hôm nay {len(bundles)} trận:')
        for bundle in bundles:
            content = bundle['content']
            model = bundle['model']
            option = bundle['no']
            home, away = content['short']
            band = _BAND[model['conf']]
            pick = [f'{home} thắng', 'Hòa', f'{away} thắng'][model['pick']]
            lines.append(f"- {content['vn'].split(' (')[0]} {home} – {away}")
            lines.append(f"  Em chọn: {pick} {vn_number(model['disp'][model['pick']] * 100, 1)}% (cách biệt {band}).")
            lines.append(
                f"  No {option['team']}: {vn_number(option['prob'] * 100, 1)}% so với giá {vn_number(option['ask'], 3)} → {option['verdict']}."
            )
            lines.append(f"  Vắng: {content['absent']}")
        lines.append('')
        lines.append('Combo: ' + (combo_text or 'Hôm nay không có combo đáng chọn.'))
    lines.append('')
    lines.append(FOOTER)
    return '\n'.join(lines)


def evening_message(date_label, updates):
    lines = [f'Cập nhật tối {date_label} (giờ Việt Nam)', '']
    if not updates:
        lines.append('Chưa lấy lại được giá và đội hình.')
    for item in updates:
        lines.append(f"- {item['kick']} {item['match']}")
        lines.append(f"  Giá Yes cửa đã chọn: {item['yes_price']} (sáng {item['morning_yes']}).")
        lines.append(f"  Giá No {item['no_team']}: {item['no_price']} (sáng {item['morning_no']}).")
        lines.append(f"  Lực lượng: {item['absent']}")
        if item.get('lineup'):
            lines.append(f"  Đội hình: {item['lineup']}")
    lines.append('')
    lines.append(FOOTER)
    return '\n'.join(lines)
