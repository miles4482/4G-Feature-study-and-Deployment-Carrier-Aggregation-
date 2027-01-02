"""Write the carrier aggregation Excel report."""
from collections import Counter, defaultdict
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break

from .earfcn import band_label

NAVY, TEAL, GOLD = '1B3A4B', '0F6C6C', 'C4A35A'
SLATE, PALE, PALE_TEAL, WHITE, LINE = '334155', 'F4F7F8', 'E6F3F3', 'FFFFFF', 'D5DEE3'
fill_navy = PatternFill('solid', fgColor=NAVY)
fill_teal = PatternFill('solid', fgColor=TEAL)
fill_pale = PatternFill('solid', fgColor=PALE)
fill_pale_teal = PatternFill('solid', fgColor=PALE_TEAL)
fill_white = PatternFill('solid', fgColor=WHITE)
fill_gold = PatternFill('solid', fgColor='FBF6EA')
fill_inferred = PatternFill('solid', fgColor='FFF4E5')
font_white_b = Font(name='Calibri', size=11, bold=True, color=WHITE)
font_white_title = Font(name='Calibri', size=20, bold=True, color=WHITE)
font_white_sub = Font(name='Calibri', size=12, color='E6EEF2')
font_section = Font(name='Calibri', size=13, bold=True, color=NAVY)
font_label = Font(name='Calibri', size=11, bold=True, color=SLATE)
font_body = Font(name='Calibri', size=11, color='1F2933')
font_small = Font(name='Calibri', size=9, italic=True, color='52606D')
font_kpi = Font(name='Calibri', size=18, bold=True, color=NAVY)
font_link = Font(name='Calibri', size=11, color=TEAL, underline='single')
thin = Border(
    left=Side(style='thin', color=LINE), right=Side(style='thin', color=LINE),
    top=Side(style='thin', color=LINE), bottom=Side(style='thin', color=LINE),
)
center = Alignment(horizontal='center', vertical='center', wrap_text=True)
left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
PREFERRED_BANDS = [1, 3, 8, 41]


def pct(part, whole):
    return None if not whole else part / whole


def aggregates(data, bands):
    cap = data['cap_rows']
    cfg = data['cfg_rows']
    n_cap = len(cap)
    maxcc = Counter(row['max_cc'] for row in cap)
    any_ca = sum(1 for row in cap if row['ca'])
    band_support, band_ca = Counter(), Counter()
    band_max = defaultdict(Counter)
    for row in cap:
        for band in row['bands']:
            band_support[band] += 1
            highest = row['band_max_cc'].get(str(band), 1)
            band_max[band][highest] += 1
            if highest >= 2:
                band_ca[band] += 1
    cfg_freq = [row for row in cfg if row['max_cc'] is not None]
    cfg_max = Counter(row['max_cc'] for row in cfg_freq)
    seen_band, scell_band = Counter(), Counter()
    for cell in data['cell_rows']:
        if cell['band']:
            seen_band[cell['band']] += cell['ue_ids_seen']
            scell_band[cell['band']] += cell['ue_ids_with_scell_list']
    return {
        'cap': cap, 'cfg': cfg, 'n_cap': n_cap, 'n_ids': data['unique_trace_ids'],
        'maxcc': maxcc, 'any_ca': any_ca, 'band_support': band_support, 'band_ca': band_ca,
        'band_max': band_max, 'cfg_any': len(cfg), 'cfg_freq': cfg_freq,
        'cfg_mod': len(cfg) - len(cfg_freq), 'cfg_max': cfg_max,
        'seen_band': seen_band, 'bands': bands,
    }


def combo_bands_for(site_bands, cap_rows):
    reported = set()
    for row in cap_rows:
        reported.update(row['bands'])
    bands = []
    for band in PREFERRED_BANDS:
        if band in site_bands or band in reported:
            bands.append(band)
    for band in site_bands:
        if band not in bands:
            bands.append(band)
    return bands


def apply_header_bar(ws, last_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    ws['A1'] = title
    ws['A2'] = subtitle
    ws['A1'].font = font_white_title
    ws['A2'].font = font_white_sub
    for col in range(1, last_col + 1):
        ws.cell(1, col).fill = fill_navy
        ws.cell(2, col).fill = fill_navy
    ws['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
    ws['A2'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 20
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.horizontalCentered = True
    ws.oddHeader.left.text = 'CA report  combined and thana code'
    ws.oddFooter.left.text = 'Capability and configured status. Activation excluded.'
    ws.oddFooter.right.text = 'Page &P of &N'
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 110
    ws.page_margins.left = 0.4
    ws.page_margins.right = 0.4
    ws.page_margins.top = 0.6
    ws.page_margins.bottom = 0.6
    ws.print_title_rows = '1:2'
    ws.sheet_properties.tabColor = NAVY


def write_table(ws, start_row, headers, rows, widths=None, pct_cols=None, num_cols=None, fills=None):
    pct_cols = pct_cols or set()
    num_cols = num_cols or set()
    for col, header in enumerate(headers, 1):
        cell = ws.cell(start_row, col, header)
        cell.font = font_white_b
        cell.fill = fill_teal
        cell.alignment = center
        cell.border = thin
    ws.row_dimensions[start_row].height = 32
    for index, row in enumerate(rows):
        rr = start_row + 1 + index
        base = fill_white if index % 2 == 0 else fill_pale
        if fills and index < len(fills) and fills[index] is not None:
            base = fills[index]
        for col, val in enumerate(row, 1):
            cell = ws.cell(rr, col, val)
            cell.font = font_body
            cell.fill = base
            cell.border = thin
            cell.alignment = Alignment(horizontal='center' if col > 1 else 'left', vertical='center', wrap_text=False)
            if col in pct_cols and isinstance(val, float):
                cell.number_format = '0.0%'
            elif col in num_cols and isinstance(val, (int, float)):
                cell.number_format = '#,##0'
        ws.row_dimensions[rr].height = 20
    if widths:
        for index, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(index)].width = width
    return start_row + len(rows)


def note(ws, row, col, text, last_col, height=32):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=last_col)
    ws.cell(row, col, text).font = font_small
    ws.cell(row, col).alignment = left_align
    ws.row_dimensions[row].height = height


def cc_bucket(maxcc, cc):
    if cc < 5:
        return maxcc.get(cc, 0)
    return sum(count for key, count in maxcc.items() if key >= 5)


def band_rows(agg):
    rows = []
    for band in agg['bands']:
        support = agg['band_support'][band]
        ca_n = agg['band_ca'][band]
        rows.append([
            band_label(band), agg['n_cap'], support, ca_n, None, None, None, None, None, None, None,
            agg['band_max'][band].get(2, 0), agg['band_max'][band].get(3, 0),
            agg['band_max'][band].get(4, 0), cc_bucket(agg['band_max'][band], 5),
            support - ca_n,
        ])
    return rows


BAND_HEADERS = [
    'Band', 'Total UE', 'UEs supporting band', 'CA capable on band', 'Band Support, %', 'CA support UEs, %',
    'CA Not support UEs, %', '2CC, %', '3CC, %', '4CC, %', '5CC & Above 5CC, %',
    'Highest 2CC', 'Highest 3CC', 'Highest 4CC', 'Highest 5CC', 'Band support, no CA on band',
]


def apply_band_formulas(ws, first, last):
    for rr in range(first, last + 1):
        ws.cell(rr, 5, f'=IF(B{rr}=0,"",C{rr}/B{rr})')
        ws.cell(rr, 6, f'=IF(B{rr}=0,"",D{rr}/B{rr})')
        ws.cell(rr, 7, f'=IF(B{rr}=0,"",(B{rr}-D{rr})/B{rr})')
        ws.cell(rr, 8, f'=IF(B{rr}=0,"",L{rr}/B{rr})')
        ws.cell(rr, 9, f'=IF(B{rr}=0,"",M{rr}/B{rr})')
        ws.cell(rr, 10, f'=IF(B{rr}=0,"",N{rr}/B{rr})')
        ws.cell(rr, 11, f'=IF(B{rr}=0,"",O{rr}/B{rr})')
        for col in range(5, 12):
            ws.cell(rr, col).number_format = '0.0%'
            ws.cell(rr, col).alignment = center
            ws.cell(rr, col).font = font_body


THANA_HEADERS = [
    'Thana code', 'Total UE', 'CA capable', 'CA support UEs, %', 'CA Not support UEs, %',
    '2CC, %', '3CC, %', '4CC, %', '5CC & Above 5CC, %',
    'Highest 2CC', 'Highest 3CC', 'Highest 4CC', 'Highest 5CC', 'No CA',
]


def apply_thana_formulas(ws, first, last):
    for rr in range(first, last + 1):
        ws.cell(rr, 4, f'=IF(B{rr}=0,"",C{rr}/B{rr})')
        ws.cell(rr, 5, f'=IF(B{rr}=0,"",(B{rr}-C{rr})/B{rr})')
        ws.cell(rr, 6, f'=IF(B{rr}=0,"",J{rr}/B{rr})')
        ws.cell(rr, 7, f'=IF(B{rr}=0,"",K{rr}/B{rr})')
        ws.cell(rr, 8, f'=IF(B{rr}=0,"",L{rr}/B{rr})')
        ws.cell(rr, 9, f'=IF(B{rr}=0,"",M{rr}/B{rr})')
        for col in range(4, 10):
            ws.cell(rr, col).number_format = '0.0%'
            ws.cell(rr, col).alignment = center
            ws.cell(rr, col).font = font_body


def chart_axis_max(max_count):
    if max_count <= 0:
        return 10
    step = 10 if max_count <= 50 else 50 if max_count <= 200 else 100 if max_count <= 500 else 200
    return ((max_count + step - 1) // step) * step


def write_band_support_combination(ws, agg, title_row):
    ws.cell(title_row, 1, 'Band support combination').font = font_section
    ws.cell(title_row, 3, 'Total UE').font = font_label
    ws.cell(title_row, 3).alignment = center
    ws.cell(title_row, 4, agg['n_cap']).font = font_label
    ws.cell(title_row, 4).number_format = '#,##0'
    ws.cell(title_row, 4).alignment = center
    bands = agg['combo_bands']
    counts = Counter(tuple(band for band in bands if band in row['bands']) for row in agg['cap'])
    observed = []
    for combo, count in counts.items():
        if count and combo:
            observed.append((combo, count))
    observed.sort(key=lambda item: (len(item[0]), item[0]))
    if counts.get((), 0):
        observed.append(((), counts[()]))
    rows = []
    for combo, count in observed:
        label = ' + '.join(f'B{band}' for band in combo) if combo else 'None of the combination bands'
        rows.append([label, count, None])
    if not rows:
        rows = [['No capability UE', 0, None]]
    header = title_row + 1
    write_table(ws, header, ['Band Support Combination', 'Ues Support for', '% of capability UEs'], rows,
                pct_cols={3}, num_cols={2})
    first = header + 1
    last = header + len(rows)
    for rr in range(first, last + 1):
        ws.cell(rr, 3, f'=IF($D${title_row}=0,"",B{rr}/$D${title_row})')
        ws.cell(rr, 3).number_format = '0.0%'
        ws.cell(rr, 3).alignment = center
        ws.cell(rr, 3).font = font_body
    ws.row_dimensions[header].height = 32
    axis_max = chart_axis_max(max((count for _, count in observed), default=0))
    major = 10 if axis_max <= 50 else 50 if axis_max <= 200 else 100 if axis_max <= 500 else 200
    chart = BarChart()
    chart.type = 'bar'
    chart.title = 'UEs in each band support combination'
    chart.x_axis.title = 'UEs'
    chart.x_axis.scaling.min = 0
    chart.x_axis.scaling.max = axis_max
    chart.x_axis.majorUnit = major
    chart.y_axis.scaling.min = 0
    chart.y_axis.scaling.max = axis_max
    chart.y_axis.majorUnit = major
    ref = Reference(ws, min_col=2, min_row=header, max_row=last)
    cats = Reference(ws, min_col=1, min_row=first, max_row=last)
    chart.add_data(ref, titles_from_data=True)
    chart.set_categories(cats)
    chart.legend = None
    chart.style = 10
    chart.x_axis.majorGridlines = None
    chart.width = 18
    chart.height = max(5.6, 0.85 * len(rows) + 2.4)
    ws.add_chart(chart, 'E' + str(title_row))
    note_row = last + 1
    band_text = ', '.join(f'B{band}' for band in bands) or 'none'
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=4)
    ws.cell(
        note_row, 1,
        'Each UE is counted in one combination only: the bands among '
        f'{band_text} that the UE supports. A UE that supports every one of those bands is counted only in that full combination. '
        'This table lists only the combinations that at least one UE on this sheet supports. '
        f'The rows sum to Total UE {agg["n_cap"]:,}.',
    ).font = font_small
    ws.cell(note_row, 1).alignment = left_align
    ws.row_dimensions[note_row].height = 62
    chart_rows = int(chart.height / 0.45) + 2
    ws.auto_filter.ref = None
    return max(note_row, title_row + chart_rows)


def write_thana_comparison(ws, title_row, scopes, combined_total):
    ws.cell(title_row, 1, 'Thana comparison').font = font_section
    rows = []
    for name, agg in scopes:
        rows.append([
            name, agg['n_cap'], agg['any_ca'], None, None, None, None, None, None,
            agg['maxcc'].get(2, 0), agg['maxcc'].get(3, 0), agg['maxcc'].get(4, 0), cc_bucket(agg['maxcc'], 5),
            agg['maxcc'].get(1, 0),
        ])
    write_table(ws, title_row + 1, THANA_HEADERS, rows, num_cols={2, 3, 10, 11, 12, 13, 14})
    apply_thana_formulas(ws, title_row + 2, title_row + 1 + len(rows))
    ws.row_dimensions[title_row + 1].height = 48
    note(ws, title_row + 2 + len(rows), 1,
         f'Each row uses that thana Total UE. Combined Total UE is {combined_total:,}. CA support UEs % is CA capable divided by Total UE. '
         'CA Not support UEs % is Total UE minus CA capable. 2CC to 5CC percentages use the highest CC count. No CA is the 1CC count.',
         14, 32)
    ws.auto_filter.ref = None
    return title_row + 2 + len(rows)


def write_summary(ws, title, subtitle, agg, scope_note, thana_scopes=None, combined_total=None):
    apply_header_bar(ws, 16, title, subtitle)
    ws.sheet_properties.tabColor = GOLD
    ws['A4'] = f'Capability: highest CC reported by the UE. {scope_note}'
    ws['A4'].font = font_section
    highest = max([5] + list(agg['maxcc']))
    cap_rows = []
    for cc in range(1, highest + 1):
        cap_rows.append([f'{cc}CC' if cc > 1 else '1CC, no CA', agg['maxcc'].get(cc, 0), pct(agg['maxcc'].get(cc, 0), agg['n_cap'])])
    cap_rows.append(['Any CA, 2CC or higher', agg['any_ca'], pct(agg['any_ca'], agg['n_cap'])])
    write_table(ws, 5, ['Highest CC', 'UEs', 'Share of capability UEs'], cap_rows,
                widths=[28, 14, 26, 18, 16, 16, 16, 18, 16, 22], pct_cols={3}, num_cols={2})
    chart = BarChart()
    chart.type = 'col'
    chart.title = 'Capability UEs by highest CC'
    chart.y_axis.title = 'UEs'
    ref = Reference(ws, min_col=2, min_row=5, max_row=5 + highest)
    cats = Reference(ws, min_col=1, min_row=6, max_row=5 + highest)
    chart.add_data(ref, titles_from_data=True)
    chart.set_categories(cats)
    chart.legend = None
    chart.style = 10
    chart.y_axis.majorGridlines = None
    chart.width = 12
    chart.height = 6.2
    ws.add_chart(chart, 'E4')

    combo_end = write_band_support_combination(ws, agg, 14)
    band_header = combo_end + 3
    if thana_scopes:
        thana_end = write_thana_comparison(ws, combo_end + 2, thana_scopes, combined_total or agg['n_cap'])
        band_header = thana_end + 3
    band_title_row = band_header - 1
    ws.cell(band_title_row, 1, 'Capability on the bands used by this scope').font = font_section
    rows = band_rows(agg)
    write_table(ws, band_header, BAND_HEADERS, rows, num_cols={2, 3, 4, 12, 13, 14, 15, 16})
    if rows:
        apply_band_formulas(ws, band_header + 1, band_header + len(rows))
    note(ws, band_header + 1 + len(rows), 1,
         f'Total UE is {agg["n_cap"]:,}. Every percentage in this table uses that Total UE. '
         'CA Not support UEs % is Total UE minus CA capable on that band. Highest CC counts are mutually exclusive.',
         16, 36)

    cfg_title = band_header + 3 + len(rows)
    ws.cell(cfg_title, 1, 'Configured SCell status').font = font_section
    cfg_sum = [
        ['Traced UE IDs', agg['n_ids'], None],
        ['UE IDs with an SCell add or modify list', agg['cfg_any'], pct(agg['cfg_any'], agg['n_ids'])],
        ['Of those, SCell frequency present, CC known', len(agg['cfg_freq']), pct(len(agg['cfg_freq']), agg['cfg_any'])],
        ['SCell list present, frequency absent', agg['cfg_mod'], pct(agg['cfg_mod'], agg['cfg_any'])],
    ]
    write_table(ws, cfg_title + 1, ['Configured item', 'Count', 'Share'], cfg_sum, pct_cols={3}, num_cols={2})
    cc_title = cfg_title + 7
    ws.cell(cc_title, 1, 'Configured UEs by highest CC, where SCell frequency was present').font = font_section
    cfg_highest = max([5] + list(agg['cfg_max']))
    cfg_cc_rows = [[f'{cc}CC', agg['cfg_max'].get(cc, 0), pct(agg['cfg_max'].get(cc, 0), len(agg['cfg_freq']))] for cc in range(2, cfg_highest + 1)]
    write_table(ws, cc_title + 1, ['Highest configured CC', 'UEs', 'Known-CC share'], cfg_cc_rows, pct_cols={3}, num_cols={2})
    band_title = cc_title + 3 + len(cfg_cc_rows)
    ws.cell(band_title, 1, 'Configured share by PCell band').font = font_section
    band_cfg_rows = []
    for band in agg['bands']:
        ues = [row for row in agg['cfg'] if band in row['pcell_bands']]
        known = [row for row in ues if row['max_cc']]
        hist = Counter(row['max_cc'] for row in known)
        band_cfg_rows.append([
            band_label(band), agg['seen_band'][band], len(ues), pct(len(ues), agg['seen_band'][band]),
            hist.get(2, 0), hist.get(3, 0), hist.get(4, 0),
        ])
    write_table(ws, band_title + 1,
                ['PCell band', 'UE IDs seen', 'UE IDs with SCell list', 'Configured share', 'Highest 2CC', 'Highest 3CC', 'Highest 4CC'],
                band_cfg_rows, pct_cols={4}, num_cols={2, 3, 5, 6, 7})
    note(ws, band_title + 2 + len(band_cfg_rows), 1,
         'Configured share uses traced UE IDs counted on the cells of that PCell band. A UE seen on two cells of the same band is counted on each cell. '
         'The 2CC, 3CC and 4CC columns count only UEs whose SCell frequency was present.',
         7, 32)
    ws.freeze_panes = 'A4'
    ws.auto_filter.ref = None
    last = band_title + 2 + len(band_cfg_rows)
    ws.print_area = f'A1:P{last}'
    ws.column_dimensions['A'].width = 46
    ws.column_dimensions['B'].width = 16
    ws.column_dimensions['C'].width = 22
    ws.column_dimensions['D'].width = 16
    for col, width in enumerate([15, 16, 18, 12, 12, 12, 16, 13, 13, 13, 13, 20], 5):
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[5].height = 36
    ws.row_dimensions[band_header].height = 52
    for rr in (cfg_title + 1, cc_title + 1, band_title + 1):
        ws.row_dimensions[rr].height = 36
    for rr in range(cfg_title + 2, cfg_title + 6):
        ws.cell(rr, 1).alignment = left_align
        ws.row_dimensions[rr].height = 28
    if thana_scopes:
        ws.row_breaks.append(Break(id=cfg_title - 1))
    ws.row_breaks.append(Break(id=band_title - 1))
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def thana_sheet(index, thana):
    if index >= 5:
        return f'T_{thana}'[:31]
    return f'{index:02d}_{thana}'[:31]


def next_report_path(folder, label):
    folder = Path(folder)
    stamp = date.today().strftime('%Y%m%d')
    version = 1
    while True:
        path = folder / f'CA_Capability_and_Configured_Report_{label}_{stamp}_v{version}.xlsx'
        if not path.exists():
            return path
        version += 1


def build_workbook(sites, assessment, output_path):
    prepared = []
    for site in sites:
        bands = site['site_bands'] or sorted({band for row in site['cap_rows'] for band in row['bands']})
        agg = aggregates(site, bands)
        agg['combo_bands'] = combo_bands_for(site['site_bands'], site['cap_rows'])
        prepared.append({'data': site, 'agg': agg, 'thana': site['thana_code'], 'short': site['short_name'], 'bands': bands})

    comb_cap, comb_cfg, comb_cells = [], [], []
    for site in prepared:
        for row in site['data']['cap_rows']:
            item = dict(row)
            item['thana'] = site['thana']
            comb_cap.append(item)
        for row in site['data']['cfg_rows']:
            item = dict(row)
            item['thana'] = site['thana']
            comb_cfg.append(item)
        for cell in site['data']['cell_rows']:
            item = dict(cell)
            item['thana'] = site['thana']
            comb_cells.append(item)
    comb_bands = []
    for site in prepared:
        for band in site['bands']:
            if band not in comb_bands:
                comb_bands.append(band)
    comb_data = {
        'cap_rows': comb_cap, 'cfg_rows': comb_cfg, 'cell_rows': comb_cells,
        'unique_trace_ids': sum(site['data']['unique_trace_ids'] for site in prepared),
    }
    comb = aggregates(comb_data, comb_bands)
    comb['combo_bands'] = combo_bands_for(
        sorted({band for site in prepared for band in site['data']['site_bands']}),
        comb_cap,
    )

    wb = Workbook()
    thana_names = ', '.join(site['thana'] for site in prepared) or 'none'
    cover = wb.active
    cover.title = 'Cover'
    apply_header_bar(cover, 14, 'Carrier Aggregation Report', f'Combined first  |  Thana codes {thana_names}  |  Capability and configured CA')
    cover.sheet_properties.tabColor = GOLD
    cover['A4'] = 'Trace identity'
    cover['A4'].font = font_section
    meta = [
        ('Report order', 'Combined result first, then each thana code.'),
        ('Thana code rule', 'First 7 characters of the site code.'),
        ('Short site tag', 'First 5 letters of the site code.'),
        ('Sites', thana_names),
        ('Combined capability UEs', f"{comb['n_cap']:,}"),
        ('Combined traced UE IDs', f"{comb['n_ids']:,}"),
        ('TMF files assessed', str(sum(1 for row in assessment if row['kind'] == 'tmf'))),
        ('Left out', 'SCell activation'),
    ]
    for site in prepared:
        data = site['data']
        window = data['window']
        meta.append((
            f"{site['thana']} window",
            f"{window[0] or 'unknown'} to {window[1] or 'unknown'}, TID {', '.join(data['tids']) or 'unknown'}, {len(data['files'])} TMF file(s)",
        ))
    for index, (key, value) in enumerate(meta):
        rr = 5 + index
        cover.cell(rr, 1, key).font = font_label
        cover.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=8)
        cover.cell(rr, 2, value).font = font_body
        for col in range(1, 9):
            cover.cell(rr, col).border = thin
            cover.cell(rr, col).fill = fill_pale if col == 1 else fill_white
            cover.cell(rr, col).alignment = left_align
        cover.row_dimensions[rr].height = 22

    kpi_row = 6 + len(meta)
    cover.cell(kpi_row, 1, 'Headline result, combined').font = font_section
    max_cc = max(comb['maxcc']) if comb['maxcc'] else 1
    blocks = [
        (1, 'CA capable', f'{pct(comb["any_ca"], comb["n_cap"]):.1%}' if comb['n_cap'] else '0.0%', f'{comb["any_ca"]:,} of {comb["n_cap"]:,} capability UEs'),
        (3, 'Capability max CC', f'{max_cc}CC', f'{comb["maxcc"].get(max_cc, 0):,} UEs reported a {max_cc}CC combination'),
        (5, 'SCell configured', f'{pct(comb["cfg_any"], comb["n_ids"]):.1%}' if comb['n_ids'] else '0.0%', f'{comb["cfg_any"]:,} of {comb["n_ids"]:,} traced UE IDs'),
        (7, 'Configured CC in trace', _configured_span(comb), 'Highest configured CC seen in the trace'),
    ]
    for col, title, value, sub in blocks:
        cover.merge_cells(start_row=kpi_row + 1, start_column=col, end_row=kpi_row + 1, end_column=col + 1)
        cover.merge_cells(start_row=kpi_row + 2, start_column=col, end_row=kpi_row + 2, end_column=col + 1)
        cover.merge_cells(start_row=kpi_row + 3, start_column=col, end_row=kpi_row + 3, end_column=col + 1)
        cover.cell(kpi_row + 1, col, title).font = font_white_b
        cover.cell(kpi_row + 1, col).fill = fill_teal
        cover.cell(kpi_row + 1, col).alignment = center
        cover.cell(kpi_row + 1, col + 1).fill = fill_teal
        cover.cell(kpi_row + 2, col, value).font = font_kpi
        cover.cell(kpi_row + 2, col).alignment = center
        cover.cell(kpi_row + 2, col).fill = fill_pale_teal
        cover.cell(kpi_row + 2, col + 1).fill = fill_pale_teal
        cover.cell(kpi_row + 3, col, sub).font = font_small
        cover.cell(kpi_row + 3, col).alignment = center
        cover.cell(kpi_row + 3, col).fill = fill_pale_teal
        cover.cell(kpi_row + 3, col + 1).fill = fill_pale_teal
        for rr in (kpi_row + 1, kpi_row + 2, kpi_row + 3):
            for cc in (col, col + 1):
                cover.cell(rr, cc).border = thin
    cover.row_dimensions[kpi_row + 2].height = 28
    cover.row_dimensions[kpi_row + 3].height = 28

    compare_scopes = [(site['thana'], site['agg']) for site in prepared] + [('Combined', comb)]
    thana_end = write_thana_comparison(cover, kpi_row + 5, compare_scopes, comb['n_cap'])
    contents_row = thana_end + 2
    cover.cell(contents_row, 1, 'Workbook contents').font = font_section
    contents = [
        ('00_File_assessment', 'Every file found in the input, including archives and skipped files'),
        ('01_How_to_read', 'Definitions, thana code rule, and the capability count flow'),
        ('02_Combined', 'Combined result. Read this first.'),
    ]
    for index, site in enumerate(prepared, 3):
        contents.append((thana_sheet(index, site['thana']), f'Thana code {site["thana"]} result'))
    contents += [
        ('05_Capability_CC', 'Highest CC count, with thana code on each row'),
        ('06_Capability_band', 'Band support and CA capability, combined and by thana code'),
        ('07_Combinations', 'Every decoded CA combination, with thana code'),
        ('08_Configured_CC', 'Configured CC counts, combined and by thana code'),
        ('09_Configured_band', 'Configured result by PCell band and local cell'),
        ('10_Carrier_sets', 'Configured PCell and SCell band sets'),
        ('11_Cell_map', 'Local cell, band, EARFCN, and band source'),
        ('12_UE_capability', 'One row per capability UE, with thana code'),
        ('13_UE_configured', 'One row per UE ID that received an SCell list'),
        ('14_Notes', 'File assessment, cell-band method, and excluded records'),
    ]
    header_row = contents_row + 1
    cover.cell(header_row, 1, 'Sheet').font = font_white_b
    cover.merge_cells(start_row=header_row, start_column=2, end_row=header_row, end_column=14)
    cover.cell(header_row, 2, 'Contents').font = font_white_b
    for col in range(1, 15):
        cover.cell(header_row, col).fill = fill_teal
        cover.cell(header_row, col).font = font_white_b
        cover.cell(header_row, col).border = thin
    for index, (sheet, desc) in enumerate(contents):
        rr = header_row + 1 + index
        cover.cell(rr, 1, sheet).font = font_link
        cover.cell(rr, 1).hyperlink = f"#'{sheet}'!A1"
        cover.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=14)
        cover.cell(rr, 2, desc).font = font_body
        fill = fill_white if index % 2 == 0 else fill_pale
        for col in range(1, 15):
            cover.cell(rr, col).fill = fill
            cover.cell(rr, col).border = thin
            cover.cell(rr, col).alignment = left_align
        cover.row_dimensions[rr].height = 20
    note(cover, header_row + 2 + len(contents), 1,
         'Combined counts add the traces. The traces have no IMSI, so a handset seen on two sites stays two trace IDs.',
         14, 28)
    for col, width in enumerate([28, 12, 14, 16, 18, 12, 12, 12, 18, 13, 13, 13, 13, 12], 1):
        cover.column_dimensions[get_column_letter(col)].width = width
    cover.freeze_panes = 'A4'
    cover.page_setup.orientation = 'landscape'

    assess = wb.create_sheet('00_File_assessment')
    apply_header_bar(assess, 8, 'File assessment', 'Every file found in the input was opened and classified.')
    assess_rows = []
    for row in assessment:
        assess_rows.append([
            row['name'], row['kind'], row['size'], row['status'], row.get('site_code') or '',
            row.get('tid') or '', row.get('records') if row.get('records') is not None else '',
            row['detail'],
        ])
    write_table(assess, 4,
                ['File', 'Kind', 'Size bytes', 'Status', 'Site code', 'TID', 'TMF records', 'Detail'],
                assess_rows, widths=[55, 14, 16, 16, 16, 12, 16, 70], num_cols={3, 7})
    assess.freeze_panes = 'A5'
    assess.auto_filter.ref = f'A4:H{4 + len(assess_rows)}'
    note(assess, 6 + len(assess_rows), 1, 'A TMF file is decoded only after it is found. Archives are extracted and every file inside is assessed.', 8)

    how = wb.create_sheet('01_How_to_read')
    apply_header_bar(how, 7, 'How to read this report', 'Combined first, then each thana code')
    how['A4'] = 'Thana code and count rules'
    how['A4'].font = font_section
    write_table(how, 5, ['Term', 'Rule'], [
        ['Thana code', 'First 7 characters of the site code.'],
        ['Short tag', 'First 5 letters of the site code. The thana code in the tables is the 7-character code.'],
        ['Combined', 'Adds the traces. Read 02_Combined before the thana sheets.'],
        ['Capability UE', 'A trace ID whose EUTRA capability container decoded and re-encoded exactly. Counted once per thana.'],
        ['Configured', 'The eNB sent sCellToAddModList. 1 added SCell = 2CC, 2 = 3CC, 3 = 4CC.'],
        ['Activated', 'Left out of this report.'],
        ['Total UE', 'On a band table, Total UE is the capability UE count of that sheet: combined, or one thana.'],
        ['Band combination', 'Each UE is counted in one combination. Only combinations with UEs are listed.'],
    ], widths=[22, 110])
    how.auto_filter.ref = None
    how['A16'] = 'Capability count flow'
    how['A16'].font = font_section
    flow_rows = []
    for site in prepared:
        data = site['data']
        exact_reports = sum(row['reports'] for row in data['cap_rows'])
        flow_rows.append([
            site['thana'], data['unique_trace_ids'], data['messages'].get('cap_info', 0),
            data['messages'].get('cap_info_eutra', 0), exact_reports, data['cap_not_exact'], site['agg']['n_cap'],
        ])
    flow_rows.append([
        'Combined', comb['n_ids'],
        sum(site['data']['messages'].get('cap_info', 0) for site in prepared),
        sum(site['data']['messages'].get('cap_info_eutra', 0) for site in prepared),
        sum(row['reports'] for site in prepared for row in site['data']['cap_rows']),
        sum(site['data']['cap_not_exact'] for site in prepared),
        comb['n_cap'],
    ])
    write_table(how, 17,
                ['Thana code', 'Trace IDs', 'Capability messages', 'EUTRA containers', 'Exact reports', 'Not exact', 'Capability UEs'],
                flow_rows, num_cols={2, 3, 4, 5, 6, 7})
    how.auto_filter.ref = None
    note(how, 19 + len(flow_rows), 1,
         'The eNB writes the 8-byte trace ID. The same ID is counted once. A later ID for the same handset cannot be joined, because the trace has no IMSI. Combined adds the thana counts.',
         7, 32)
    how.freeze_panes = 'A4'
    how.column_dimensions['A'].width = 22
    how.column_dimensions['B'].width = 110

    summary = wb.create_sheet('02_Combined')
    write_summary(summary, 'Combined summary', 'All thana codes together. Capability percentages use the combined Total UE.',
                  comb, 'Combined capability UEs.', thana_scopes=compare_scopes, combined_total=comb['n_cap'])
    for index, site in enumerate(prepared, 3):
        ws = wb.create_sheet(thana_sheet(index, site['thana']))
        write_summary(
            ws, f'{site["thana"]} summary',
            f'Thana code {site["thana"]}. Short tag {site["short"]}. Capability percentages use the {site["thana"]} Total UE.',
            site['agg'], f'{site["thana"]} capability UEs.',
        )

    scopes = [('Combined', comb)] + [(site['thana'], site['agg']) for site in prepared]
    ccsh = wb.create_sheet('05_Capability_CC')
    apply_header_bar(ccsh, 6, 'UE capability by CC', 'Highest downlink CC count. Combined first, then each thana code.')
    rows = []
    highest = max([5] + [cc for _, agg in scopes for cc in agg['maxcc']])
    for name, agg in scopes:
        for cc in range(1, highest + 1):
            rows.append([name, cc, 'No CA combination' if cc == 1 else f'Highest combination is {cc}CC',
                         agg['maxcc'].get(cc, 0), pct(agg['maxcc'].get(cc, 0), agg['n_cap']), agg['n_cap']])
    write_table(ccsh, 4, ['Thana code', 'Highest CC', 'Meaning', 'UEs', 'Share of capability UEs', 'Capability UE base'],
                rows, widths=[16, 14, 42, 14, 28, 24], pct_cols={5}, num_cols={4, 6})
    note(ccsh, 6 + len(rows), 1, 'Share uses the capability UE base of that thana code, or the combined base on Combined rows.', 6)
    ccsh.freeze_panes = 'A5'
    ccsh.auto_filter.ref = f'A4:F{4 + len(rows)}'

    bd = wb.create_sheet('06_Capability_band')
    apply_header_bar(bd, 13, 'UE capability by band', 'Every band reported by the capability UEs. Combined first, then each thana code.')
    band_table, band_fills = [], []
    for name, agg, site_bands in [('Combined', comb, set(comb_bands))] + [(site['thana'], site['agg'], set(site['bands'])) for site in prepared]:
        for band, support in sorted(agg['band_support'].items(), key=lambda item: (-item[1], item[0])):
            ca_n = agg['band_ca'][band]
            band_table.append([
                name, band, band_label(band), 'Site band' if band in site_bands else 'Other reported band',
                support, pct(support, agg['n_cap']), ca_n, pct(ca_n, support) if support else None,
                agg['band_max'][band].get(2, 0), agg['band_max'][band].get(3, 0), agg['band_max'][band].get(4, 0),
                cc_bucket(agg['band_max'][band], 5), support - ca_n,
            ])
            band_fills.append(fill_pale_teal if band in site_bands else None)
    write_table(bd, 4,
                ['Thana code', 'Band', 'Band name', 'Role', 'UEs supporting band', 'Share of capability UEs', 'CA capable on band',
                 'CA share of band UEs', 'Highest 2CC', 'Highest 3CC', 'Highest 4CC', 'Highest 5CC', 'No CA on band'],
                band_table, widths=[16, 10, 16, 22, 22, 24, 20, 22, 14, 14, 14, 14, 16],
                pct_cols={6, 8}, num_cols={5, 7, 9, 10, 11, 12, 13}, fills=band_fills)
    note(bd, 6 + len(band_table), 1, 'Site-band rows are shaded. UEs can still report a band that the serving site does not use.', 13, 32)
    bd.freeze_panes = 'A5'
    bd.auto_filter.ref = f'A4:M{4 + len(band_table)}'
    bd.print_title_rows = '1:4'

    cb = wb.create_sheet('07_Combinations')
    apply_header_bar(cb, 9, 'CA combinations reported by UEs', 'Every decoded combination of 2CC or higher. One UE can appear in many rows.')
    combo_table, combo_fills = [], []
    for site in prepared:
        for row in site['data']['combo_rows']:
            site_bands = ', '.join(f'B{band}' for band in row['site_bands']) if row['site_bands'] else 'None of the site bands'
            combo_table.append([
                site['thana'], row['cc'], row['combination'], ', '.join(str(band) for band in row['bands']), site_bands,
                row['ues'], pct(row['ues'], site['agg']['n_cap']), 'Yes' if 8 in row['bands'] else 'No', row['source_fields'],
            ])
            combo_fills.append(fill_gold if 8 in row['bands'] else None)
    write_table(cb, 4,
                ['Thana code', 'CC', 'Combination', 'Bands', 'Site bands in combination', 'UEs', 'Share of that thana capability UEs', 'Includes L900', 'Capability field'],
                combo_table, widths=[14, 8, 36, 28, 32, 12, 28, 16, 36],
                pct_cols={7}, num_cols={6}, fills=combo_fills)
    note(cb, 6 + len(combo_table), 1, 'Rows that include Band 8 are shaded. Share uses the capability UE count of that thana code.', 9)
    cb.freeze_panes = 'A5'
    cb.auto_filter.ref = f'A4:I{4 + max(len(combo_table), 1)}'
    cb.print_title_rows = '1:4'

    cf = wb.create_sheet('08_Configured_CC')
    apply_header_bar(cf, 6, 'Configured CA by CC', 'SCell configuration read from RRC_CONN_RECFG. Combined first, then each thana code.')
    rows = []
    cfg_highest = max([5] + [cc for _, agg in scopes for cc in agg['cfg_max']])
    for name, agg in scopes:
        rows.append([name, 'UE IDs with any SCell add or modify list', agg['cfg_any'], pct(agg['cfg_any'], agg['n_ids']), agg['n_ids']])
        rows.append([name, 'UE IDs whose highest configured CC is known', len(agg['cfg_freq']), pct(len(agg['cfg_freq']), agg['n_ids']), agg['n_ids']])
        rows.append([name, 'UE IDs with SCell list but no SCell frequency', agg['cfg_mod'], pct(agg['cfg_mod'], agg['cfg_any']), agg['cfg_any']])
        for cc in range(2, cfg_highest + 1):
            rows.append([name, f'Highest configured CC {cc}', agg['cfg_max'].get(cc, 0), pct(agg['cfg_max'].get(cc, 0), len(agg['cfg_freq'])), len(agg['cfg_freq'])])
    write_table(cf, 4, ['Thana code', 'Item', 'UE IDs', 'Share', 'Share base'],
                rows, widths=[16, 56, 14, 14, 16], pct_cols={4}, num_cols={3, 5})
    note(cf, 6 + len(rows), 1, 'Configured CC is the highest number of carriers in one SCell add list: 1 added SCell = 2CC, 2 = 3CC, 3 = 4CC.', 5, 28)
    cf.freeze_panes = 'A5'
    cf.auto_filter.ref = f'A4:E{4 + len(rows)}'

    cband = wb.create_sheet('09_Configured_band')
    apply_header_bar(cband, 9, 'Configured CA by PCell band and local cell', 'Share of traced UE IDs on that band or cell that received an SCell list.')
    rows = []
    for site in prepared:
        agg = site['agg']
        for band in site['bands']:
            ues = [row for row in agg['cfg'] if band in row['pcell_bands']]
            known = [row for row in ues if row['max_cc']]
            hist = Counter(row['max_cc'] for row in known)
            rows.append([
                site['thana'], band_label(band), agg['seen_band'][band], len(ues), pct(len(ues), agg['seen_band'][band]),
                hist.get(2, 0), hist.get(3, 0), hist.get(4, 0), len(ues) - len(known),
            ])
    write_table(cband, 4,
                ['Thana code', 'PCell band', 'UE IDs seen', 'UE IDs with SCell list', 'Configured share', 'Highest 2CC', 'Highest 3CC', 'Highest 4CC', 'CC unknown'],
                rows, widths=[14, 16, 16, 24, 18, 14, 14, 14, 14], pct_cols={5}, num_cols={3, 4, 6, 7, 8, 9})
    cband.auto_filter.ref = None
    start = 6 + len(rows)
    cband.cell(start, 1, 'Local cell detail').font = font_section
    headers = ['Thana code', 'Local cell', 'Band', 'EARFCN', 'Band source', 'UE IDs seen', 'UE IDs with SCell list', 'Configured share']
    for col, header in enumerate(headers, 1):
        cell = cband.cell(start + 1, col, header)
        cell.font = font_white_b
        cell.fill = fill_teal
        cell.alignment = center
        cell.border = thin
    rr = start + 2
    for site in prepared:
        for cell in site['data']['cell_rows']:
            vals = [site['thana'], cell['local_cell'], band_label(cell['band']) if cell['band'] else '', cell['earfcn'], cell['band_source'],
                    cell['ue_ids_seen'], cell['ue_ids_with_scell_list'], pct(cell['ue_ids_with_scell_list'], cell['ue_ids_seen'])]
            inferred = cell['band_source'] and not str(cell['band_source']).startswith('SIB1')
            base = fill_inferred if inferred else fill_white
            for col, val in enumerate(vals, 1):
                item = cband.cell(rr, col, val)
                item.font = font_body
                item.fill = base
                item.border = thin
                item.alignment = center
                if col == 8 and isinstance(val, float):
                    item.number_format = '0.0%'
                if col in (6, 7):
                    item.number_format = '#,##0'
            rr += 1
    note(cband, rr + 1, 1, 'Amber rows use handover arrival EARFCN because SIB1 for that local cell was not decoded. A weak plurality means the top EARFCN was under 60 percent of arrivals.', 8, 32)
    cband.freeze_panes = 'A5'
    cband.column_dimensions['E'].width = 42

    ps = wb.create_sheet('10_Carrier_sets')
    apply_header_bar(ps, 7, 'Configured carrier sets', 'PCell band plus each added SCell band.')
    pair_table, pair_fills = [], []
    for site in prepared:
        for row in site['data']['pair_rows']:
            includes = row['pcell_band'] == 8 or (row['carrier_set'] and 'B8' in row['carrier_set'])
            pair_table.append([site['thana'], row['cc'], band_label(row['pcell_band']) if row['pcell_band'] else '', row['carrier_set'], row['events'], row['ues'],
                               'Yes' if includes else 'No'])
            pair_fills.append(fill_gold if includes else None)
    write_table(ps, 4, ['Thana code', 'CC', 'PCell band', 'Carrier set', 'Add events', 'UE IDs', 'Includes L900'],
                pair_table, widths=[14, 10, 16, 36, 14, 12, 16], num_cols={5, 6}, fills=pair_fills)
    note(ps, 6 + len(pair_table), 1, 'A UE can appear in more than one carrier-set row if later reconfigurations added a different SCell set.', 7)
    ps.freeze_panes = 'A5'
    ps.auto_filter.ref = f'A4:G{4 + max(len(pair_table), 1)}'

    cm = wb.create_sheet('11_Cell_map')
    apply_header_bar(cm, 8, 'Local cell band map', 'Band used to classify PCell and configured carrier sets.')
    cell_table, cell_fills = [], []
    for site in prepared:
        for cell in site['data']['cell_rows']:
            cell_table.append([site['thana'], cell['local_cell'], cell['band'], band_label(cell['band']), cell['earfcn'], cell['band_source'], cell['ue_ids_seen'], cell['ue_ids_with_scell_list']])
            cell_fills.append(None if str(cell['band_source']).startswith('SIB1') else fill_inferred)
    write_table(cm, 4, ['Thana code', 'Local cell', 'Band number', 'Band', 'EARFCN', 'Band source', 'UE IDs seen', 'UE IDs with SCell list'],
                cell_table, widths=[14, 12, 14, 16, 12, 42, 14, 24], num_cols={7, 8}, fills=cell_fills)
    note(cm, 6 + len(cell_table), 1, 'SIB1 is the first source for a local cell band. When SIB1 is absent, the band comes from the EARFCN of handovers that arrived on that cell.', 8, 36)
    cm.freeze_panes = 'A5'
    cm.auto_filter.ref = f'A4:H{4 + max(len(cell_table), 1)}'

    ue = wb.create_sheet('12_UE_capability')
    apply_header_bar(ue, 16, 'Capability UE list', 'One row per UE with an exact EUTRA capability decode.')
    ue_table = []
    for site in prepared:
        for row in sorted(site['data']['cap_rows'], key=lambda item: (-item['max_cc'], item['ue'])):
            ue_table.append([
                site['thana'], row['ue'], row['reports'], ', '.join(str(cell) for cell in row['cells']), row['release'], row['category'],
                ', '.join(f'B{band}' for band in row['bands']), row['max_cc'], 'Yes' if row['ca'] else 'No',
                row['band_max_cc'].get('8', ''), row['band_max_cc'].get('3', ''), row['band_max_cc'].get('1', ''), row['band_max_cc'].get('41', ''),
                row['combo_count'], ', '.join(row['combos']),
            ])
    write_table(ue, 4,
                ['Thana code', 'Trace UE ID', 'EUTRA reports', 'Local cells', 'AS release', 'UE category', 'Supported bands', 'Highest CC', 'CA capable',
                 'B8 highest CC', 'B3 highest CC', 'B1 highest CC', 'B41 highest CC', 'CA combinations', 'Combination list'],
                ue_table, widths=[14, 20, 16, 16, 14, 14, 36, 14, 14, 16, 16, 16, 16, 18, 88],
                num_cols={3, 8, 14})
    ue.freeze_panes = 'C5'
    ue.print_title_rows = '1:4'
    ue.print_title_cols = 'A:B'
    ue.auto_filter.ref = f'A4:O{4 + max(len(ue_table), 1)}'
    note(ue, 6 + len(ue_table), 1, 'Trace UE ID is the 8-byte identifier from the Uu trace header. It is not an IMSI. Blank band CC means the UE did not report that band.', 15)
    ue.page_setup.fitToPage = False
    ue.sheet_properties.pageSetUpPr.fitToPage = False
    ue.page_setup.scale = 70
    ue.sheet_view.zoomScale = 100

    uc = wb.create_sheet('13_UE_configured')
    apply_header_bar(uc, 12, 'Configured UE list', 'One row per trace UE ID that received an SCell add or modify list.')
    cfg_table = []
    for site in prepared:
        for row in sorted(site['data']['cfg_rows'], key=lambda item: (-(item['max_cc'] or 0), item['ue'])):
            cfg_table.append([
                site['thana'], row['ue'], row['first'], row['last'], ', '.join(str(cell) for cell in row['cells']),
                ', '.join(band_label(band) for band in row['pcell_bands']),
                row['events'], row['freq_events'], row['mod_events'],
                row['max_cc'] if row['max_cc'] else 'Unknown',
                ', '.join(row['carrier_sets']) if row['carrier_sets'] else 'Frequency not present',
            ])
    write_table(uc, 4,
                ['Thana code', 'Trace UE ID', 'First SCell list', 'Last SCell list', 'Local cells', 'PCell band',
                 'SCell list events', 'Events with frequency', 'Events without frequency', 'Highest configured CC', 'Carrier sets'],
                cfg_table, widths=[14, 20, 22, 22, 16, 28, 18, 22, 24, 24, 46],
                num_cols={7, 8, 9})
    uc.freeze_panes = 'C5'
    uc.print_title_rows = '1:4'
    uc.print_title_cols = 'A:B'
    uc.auto_filter.ref = f'A4:K{4 + max(len(cfg_table), 1)}'
    note(uc, 6 + len(cfg_table), 1, 'Highest configured CC is Unknown when every SCell list for that UE omitted the SCell frequency.', 11)

    nt = wb.create_sheet('14_Notes')
    apply_header_bar(nt, 4, 'Notes and limits', 'What this run covered, and what was excluded')
    notes = [
        ['Report order', '02_Combined is the combined result. The following sheets are the thana-code results.'],
        ['Thana code', 'Thana code is the first 7 characters of the site code. Short tag is the first 5 letters.'],
        ['File assessment', f'{len(assessment):,} files were assessed. {sum(1 for row in assessment if row["kind"] == "tmf"):,} were TMF files.'],
        ['Combined base', f'{comb["n_cap"]:,} capability UEs and {comb["n_ids"]:,} traced UE IDs. These are sums of the site traces.'],
        ['UE identifier', 'The ID is the 8-byte trace identifier. It is not an IMSI. Combined counts add the sites.'],
        ['Cell band', 'SIB1 confirms a local cell band when it is present. Otherwise the band comes from handover arrival EARFCN.'],
        ['Activation', 'Activation is excluded from this report.'],
    ]
    for site in prepared:
        data = site['data']
        notes.append([
            f'{site["thana"]} sample',
            f'Site {data["site_code"]}, TID {", ".join(data["tids"]) or "unknown"}, {data["window"][0]} to {data["window"][1]}. '
            f'{len(data["files"])} TMF files, {data["messages"].get("records", 0):,} records. '
            f'{site["agg"]["n_cap"]:,} capability UEs. {data["cap_not_exact"]:,} EUTRA containers did not re-encode exactly.',
        ])
    nt.cell(4, 1, 'Item').font = font_white_b
    nt.merge_cells('B4:D4')
    nt.cell(4, 2, 'Detail').font = font_white_b
    for col in range(1, 5):
        nt.cell(4, col).fill = fill_teal
        nt.cell(4, col).border = thin
        nt.cell(4, col).font = font_white_b
    for index, (key, value) in enumerate(notes):
        rr = 5 + index
        nt.cell(rr, 1, key).font = font_label
        nt.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=4)
        nt.cell(rr, 2, value).font = font_body
        nt.cell(rr, 2).alignment = left_align
        fill = fill_white if index % 2 == 0 else fill_pale
        for col in range(1, 5):
            nt.cell(rr, col).fill = fill
            nt.cell(rr, col).border = thin
            nt.cell(rr, col).alignment = left_align
        nt.row_dimensions[rr].height = 36
    nt.column_dimensions['A'].width = 28
    nt.column_dimensions['B'].width = 36
    nt.column_dimensions['C'].width = 36
    nt.column_dimensions['D'].width = 36
    nt.freeze_panes = 'A5'

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path


def _configured_span(agg):
    values = sorted(cc for cc in agg['cfg_max'] if cc)
    if not values:
        return 'None'
    return ' / '.join(str(cc) for cc in values)
