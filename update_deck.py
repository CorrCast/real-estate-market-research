"""Windows desktop Office bridge adapted from Research_Report_Update.py.
Usage: py -3.11 update_deck.py input.xlsx template.pptx new.pptx
Use trusted files in a dedicated Office session. The original template stays intact.
"""
import re
import sys
from pathlib import Path
from time import sleep


def anchors(presentation):
    slots = {}
    for slide in presentation.Slides:
        for shape in slide.Shapes:
            match = re.fullmatch(r'ChartSlot_(\d+)', shape.Name)
            if match:
                key = int(match[1])
                if key in slots:
                    raise ValueError(f'Duplicate slot {key}')
                slots[key] = slide, shape
    return slots


def refresh(source, template, output):
    import win32com.client as win32
    if output.exists() or output.suffix.lower() != '.pptx':
        raise ValueError('Choose a new .pptx output filename')
    excel = book = deck = None
    try:
        excel = win32.DispatchEx('Excel.Application')
        excel.Visible = True
        excel.AutomationSecurity = 3
        book = excel.Workbooks.Open(str(source), UpdateLinks=0, ReadOnly=True)
        charts = {}
        for chart in book.Worksheets('Analysis Panel').ChartObjects():
            if chart.Name.isdigit():
                key = int(chart.Name)
                if key in charts:
                    raise ValueError(f'Duplicate chart {key}')
                charts[key] = chart
        app = win32.Dispatch('PowerPoint.Application')
        deck = app.Presentations.Open(str(template), ReadOnly=True, Untitled=True, WithWindow=True)
        slots = anchors(deck)
        required = set(range(1,38))
        if set(slots) != required or not required.issubset(charts):
            raise ValueError(f'Check slots {required ^ set(slots)} and charts {required - set(charts)}')
        for key, (slide, old) in slots.items():
            charts[key].Chart.CopyPicture(Appearance=1, Format=-4147)
            sleep(.25)
            pic = slide.Shapes.PasteSpecial(DataType=2).Item(1)
            pic.LockAspectRatio = -1
            pic.Width = min(old.Width, old.Height * pic.Width / pic.Height)
            pic.Left = old.Left + (old.Width - pic.Width)/2
            pic.Top = old.Top + (old.Height - pic.Height)/2
            old.Delete()
            pic.Name = f'ChartSlot_{key}'
            print(f'Chart {key} -> slide {slide.SlideIndex}')
        assert set(anchors(deck)) == required
        deck.SaveAs(str(output), 24)
    finally:
        if deck is not None:
            deck.Saved = True
            deck.Close()
        if book is not None:
            book.Close(False)
        if excel is not None:
            excel.Quit()


if __name__ == '__main__':
    refresh(*(Path(arg).resolve() for arg in sys.argv[1:]))
