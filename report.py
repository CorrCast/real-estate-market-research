"""Research edition. Python 3.11+, python-pptx 1.0.2, matplotlib, openpyxl."""
from pathlib import Path
from datetime import datetime
from io import BytesIO
import sys

# Last observed value in each calendar month, from DATA FEED.
# Month, mortgage, 10Y, SOFR, 3M, Case-Shiller, listings, sales, STL stress
SAMPLE = """
2023-01 6.13 3.52 4.31 4.58 292.698 616869 - -0.5083
2023-02 6.5 3.92 4.55 4.72 293.494 579268 - -0.2278
2023-03 6.32 3.48 4.87 4.68 297.412 562453 - -0.2687
2023-04 6.43 3.44 4.81 4.95 301.519 562979 - -0.2889
2023-05 6.57 3.64 5.08 5.26 305.382 582451 - -0.3199
2023-06 6.71 3.81 5.09 5.17 308.341 614336 - -0.6943
2023-07 6.81 3.97 5.31 5.28 310.265 647145 - -0.7567
2023-08 7.18 4.09 5.31 5.32 311.628 669765 - -0.6771
2023-09 7.31 4.59 5.31 5.32 312.482 702470 - -0.4939
2023-10 7.79 4.88 5.35 5.33 312.829 738119 - -0.3434
2023-11 7.22 4.37 5.33 5.25 312.067 755529 - -0.7316
2023-12 6.61 3.88 5.38 5.2 310.888 714214 - -0.4153
2024-01 6.69 3.99 5.32 5.22 310.759 665603 - -0.8301
2024-02 6.94 4.25 5.32 5.25 312.678 664745 - -0.6699
2024-03 6.79 4.2 5.34 5.23 316.857 694844 - -0.9315
2024-04 7.17 4.69 5.34 5.25 320.787 734324 - -0.8376
2024-05 7.03 4.51 5.34 5.25 323.726 787726 - -0.8471
2024-06 6.86 4.36 5.33 5.22 325.286 839960 - -0.8329
2024-07 6.78 4.09 5.38 5.15 325.6 883905 - -0.6184
2024-08 6.35 3.91 5.32 4.98 325.045 908944 - -0.6465
2024-09 6.08 3.81 4.96 4.52 324.664 937267 - -0.2664
2024-10 6.72 4.28 4.9 4.44 323.982 954201 - -0.3802
2024-11 6.81 4.18 4.59 4.39 323.7 952414 - -0.6157
2024-12 6.85 4.58 4.49 4.23 323.317 871518 - -0.6189
2025-01 6.95 4.58 4.38 4.2 323.671 829376 - -0.7583
2025-02 6.76 4.24 4.39 4.2 325.14 847825 - -0.4508
2025-03 6.65 4.23 4.41 4.21 327.756 892561 - -0.6185
2025-04 6.81 4.17 4.41 4.2 329.913 959251 - -0.2616
2025-05 6.89 4.41 4.35 4.25 331.428 1036101 4040000 -0.5331
2025-06 6.77 4.24 4.45 4.24 331.611 1082520 3980000 -0.7009
2025-07 6.72 4.37 4.39 4.24 330.947 1102787 4030000 -0.7983
2025-08 6.56 4.23 4.34 4.05 329.854 1098681 4030000 -0.6064
2025-09 6.3 4.16 4.24 3.86 328.878 1100407 4080000 -0.5355
2025-10 6.17 4.11 4.22 3.73 328.239 1099856 4110000 -0.459
2025-11 6.23 4.02 4.12 3.73 327.817 1072266 4090000 -0.3927
2025-12 6.15 4.18 3.87 3.57 326.968 976833 4270000 -0.5763
2026-01 6.1 4.26 3.68 3.58 326.481 912696 4020000 -0.6737
2026-02 5.98 3.97 3.68 3.59 327.592 915717 4130000 -0.4384
2026-03 6.38 4.3 3.68 3.61 329.938 947866 4010000 -0.1773
2026-04 6.3 4.4 3.66 3.59 - 1002935 4040000 -0.6748
2026-05 6.53 4.45 3.63 3.6 - 1058693 4170000 -0.6874
2026-06 6.49 4.44 3.68 3.74 - - - -0.6445
"""
COLUMNS = [14, 2, 166, 5, 45, 42, 39, 20]


def extract(path):
    """Use each series' own date column. Never align series by row number."""
    from openpyxl import load_workbook
    from openpyxl.utils.datetime import from_excel
    book = load_workbook(path, read_only=True, data_only=True)
    data = [{} for _ in COLUMNS]
    for row in book['DATA FEED'].values:
        for i, series in zip(COLUMNS, data):
            dt, value = row[i-2:i]
            if not isinstance(value, (int, float)):
                continue
            if type(dt) in (float, int):
                dt = from_excel(dt, book.epoch)
            if not isinstance(dt, datetime):
                continue
            month = dt.strftime('%Y-%m')
            if '2023-01' <= month <= '2026-06':
                if month not in series or dt > series[month][0]:
                    series[month] = (dt, value)
    book.close()
    return {m: [s[m][1] if m in s else None for s in data]
            for m in sorted(set().union(*data))}


def snapshot():
    return {m: [None if x == '-' else float(x) for x in values]
            for m, *values in map(str.split, SAMPLE.strip().splitlines())}


def panels(data):
    assert len(data) == 42
    items = [
        ('30-year fixed mortgage', 0, '%', 'A lower rate than last June still leaves a higher refinancing hurdle than in February.'),
        ('10-year Treasury', 1, '%', 'Long yields rose over the year even as mortgage rates fell. Separate the benchmark from the spread.'),
        ('Mortgage less Treasury', 8, ' bp', 'A narrower gap cushioned the rise in long yields. Weekly and daily observations can differ by several days.'),
        ('Overnight funding | SOFR', 2, '%', 'Floating-rate exposure resets on a different clock from fixed mortgages. Floors and reset dates matter.'),
        ('Treasury curve | 10Y less 3M', 9, ' bp', 'A positive slope describes the gap between two maturities. It does not measure loan availability.'),
        ('National home prices | Case-Shiller', 4, '', 'The March reading is close to a year earlier. Check local comparable sales before drawing a collateral conclusion.'),
        ('Active listings', 5, 'M', 'Compare May with May to reduce seasonal distortion. A listing count alone cannot establish time to sale.'),
        ('Existing home sales', 6, 'M', 'Higher reported sales and higher inventory can coexist. Verify turnover locally before changing an exit timeline.')]
    for title, i, unit, note in items:
        points = []
        for month, row in sorted(data.items()):
            value = row[i] if i < 8 else round(100*(row[0]-row[1] if i == 8 else row[1]-row[3]))
            if value is not None:
                points.append((month, value / 1e6 if unit == 'M' else value))
        m, last = points[-1]
        prior = dict(points)[str(int(m[:4])-1)+m[4:]]
        change = (f'{100*(last/prior-1):+.1f}% YoY' if i in (4,5,6)
                  else f'{(last-prior)*(100 if unit=="%" else 1):+.0f} bp YoY')
        label = (f'{last:.0f}' if unit == ' bp' else f'{last:.2f}') + unit
        yield title, points, m, label, change, note


def chart(ax, item, n):
    title, points, m, label, change, _ = item
    dates, y = zip(*points)
    x = range(len(y))
    color = ['#087c79','#365aa2','#b45b2a','#694ab2'][n//2]
    ax.set_facecolor('#f5f8fa')
    ax.plot(x, y, color=color, lw=2.2)
    ax.fill_between(x, y, min(y), color=color, alpha=.08)
    ax.scatter(len(y)-1, y[-1], color=color, s=38, zorder=4)
    if min(y) < 0 < max(y):
        ax.axhline(0, color='#617387', linestyle='--', lw=1)
    ticks = [round(j*(len(y)-1)/3) for j in range(4)]
    ax.set_xticks(ticks, [datetime.strptime(dates[j],'%Y-%m').strftime("%b %y") for j in ticks])
    ax.tick_params(length=0, pad=7, colors='#495f72', labelsize=10)
    ax.spines[:].set_visible(False)
    ax.grid(axis='y', color='#dae3eb', lw=.7)
    ax.set_axisbelow(True)
    ax.set_title(f'{n+1:02}   {title}', loc='left', pad=40, color='#132f46', weight='bold', size=15)
    ax.text(0,1.06,f'{label}    /    {change}', transform=ax.transAxes, color=color, weight='bold', fontsize=13)


def build(data):
    import matplotlib.pyplot as plt
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    items = list(panels(data))
    fig, axes = plt.subplots(4, 2, figsize=(13, 14))
    fig.subplots_adjust(left=.07, right=.975, top=.92, bottom=.04, hspace=.83, wspace=.21)
    for n, (ax, item) in enumerate(zip(axes.flat, items)):
        chart(ax, item, n)
    plt.rcParams['svg.fonttype'] = 'none'
    fig.savefig('markets.svg', metadata={'Date': None})
    plt.close(fig)
    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(13.33), Inches(7.5)

    def text(x, y, width, height, body, size, color='15344A'):
        box = slide.shapes.add_textbox(*map(Inches, (x,y,width,height))).text_frame
        box.word_wrap = True
        box.text = body
        p = box.paragraphs[0]
        p.font.name = 'Calibri'
        p.font.size = Pt(size)
        p.font.color.rgb = RGBColor.from_string(color)

    for n, item in enumerate(items):
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        text(.55,.3,12,.5,'REAL ESTATE RESEARCH     /     Q2 2026                                      MARKET BRIEF     /     %02d' % (n+1),14,'087C79')
        fig, ax = plt.subplots(figsize=(8,4.8))
        fig.subplots_adjust(top=.77, left=.11, right=.97, bottom=.13)
        chart(ax,item,n)
        buf = BytesIO()
        fig.savefig(buf, format='png', dpi=165)
        plt.close(fig)
        slide.shapes.add_picture(buf, Inches(.35), Inches(1.24), width=Inches(8.05))
        text(8.75,1.46,4,.5,'LATEST  /  '+item[2],14,'087C79')
        text(8.75,2,4,.8,item[3],34)
        text(8.75,2.9,4,.5,item[4],18,'087C79')
        text(8.75,3.65,3.98,2.8,item[5],18)
        text(.55,6.85,12,.4,'Source: DATA FEED  /  Last observation per month  /  Historical research only  /  bp = basis points, M = millions',12,'506579')
    deck.save('market-brief.pptx')


if __name__ == '__main__':
    data = snapshot()
    if len(sys.argv) > 1:
        if extract(Path(sys.argv[1])) != data:
            raise ValueError('Workbook differs from editorial snapshot. Review data and commentary before publishing.')
    build(data)
