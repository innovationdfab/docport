"""Render the generated workbook's print areas, without an Office runtime."""
from io import BytesIO
from base64 import b64encode
from functools import lru_cache
from PIL import Image, ImageDraw
from datetime import date, datetime
from xml.sax.saxutils import escape
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
from reportlab.pdfgen import canvas
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.colors import HexColor, black
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import Paragraph
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT


def color(value, default=black):
    if value is not None and value.type == 'rgb' and isinstance(value.rgb, str):
        return HexColor('#' + value.rgb[-6:])
    return default


def display(cell):
    value = cell.value
    if value is None:
        return ''
    if isinstance(value, (datetime, date)):
        return value.strftime('%d-%m-%Y')
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        fmt = cell.number_format.split(';')[0]
        if '%' in fmt:
            return f'{value:.2%}'
        if '.' in fmt and '0' in fmt.split('.')[-1]:
            decimals = fmt.split('.')[-1].count('0')
            return format(value, f'{"," if "," in fmt else ""}.{decimals}f')
    return str(value)


@lru_cache(maxsize=32)
def checkbox_image(checked, rgb):
    image = Image.new('RGBA', (96, 96), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)
    draw.rectangle((7, 7, 88, 88), outline=rgb, width=7)
    if checked:
        draw.line([(22, 47), (40, 67), (75, 24)], fill=rgb, width=9, joint='curve')
    buffer = BytesIO()
    image.save(buffer, format='PNG')
    return 'data:image/png;base64,' + b64encode(buffer.getvalue()).decode('ascii')


def render_checkboxes(value, size, ink):
    rgb = tuple(round(channel * 255) for channel in (ink.red, ink.green, ink.blue)) + (255,)
    for symbol, checked in (('\u2610', False), ('\u2611', True)):
        if symbol in value:
            uri = checkbox_image(checked, rgb)
            side = size * .82
            value = value.replace(symbol, f'<img src="{uri}" width="{side}" height="{side}" valign="baseline"/>')
    return value


def workbook_to_pdf(source):
    workbook = load_workbook(source, data_only=True)
    output = BytesIO()
    pdf = canvas.Canvas(output, pagesize=A4)
    pdf.setTitle('Export Documents')
    try:
        for sheet in workbook:
            if sheet.sheet_state != 'visible':
                continue
            areas = list(sheet.print_area.ranges) if hasattr(sheet.print_area, 'ranges') else None
            if not areas:
                # openpyxl exposes print_area as a sheet-qualified string.
                areas = [part.rsplit('!', 1)[-1] for part in str(sheet.print_area or sheet.dimensions).split(',')]
            for area in areas:
                c0, r0, c1, r1 = range_boundaries(str(area).replace('$', ''))
                widths = {}
                for col in range(c0, c1 + 1):
                    dim = next((d for d in sheet.column_dimensions.values() if d.min and d.min <= col <= d.max), None)
                    widths[col] = 0 if dim and dim.hidden else ((dim.width if dim else sheet.sheet_format.defaultColWidth or 8.43) * 7 + 5) * .75
                heights = {r: 0 if sheet.row_dimensions[r].hidden else (sheet.row_dimensions[r].height or sheet.sheet_format.defaultRowHeight or 15) for r in range(r0, r1 + 1)}
                merges = {}
                covered = set()
                for m in sheet.merged_cells.ranges:
                    if m.min_row >= r0 and m.max_row <= r1 and m.min_col >= c0 and m.max_col <= c1:
                        merges[m.min_row, m.min_col] = (m.max_row, m.max_col)
                        covered.update((r,c) for r in range(m.min_row,m.max_row+1) for c in range(m.min_col,m.max_col+1) if (r,c)!=(m.min_row,m.min_col))
                paragraphs = {}
                for r in range(r0,r1+1):
                    for c in range(c0,c1+1):
                        if (r,c) in covered or not heights[r] or not widths[c]:
                            continue
                        cell = sheet.cell(r,c)
                        value = display(cell)
                        if not value:
                            continue
                        end_r,end_c = merges.get((r,c),(r,c))
                        width = sum(widths[k] for k in range(c,end_c+1))
                        font = cell.font
                        size = float(font.sz or 11)
                        face = 'Helvetica' + ('-BoldOblique' if font.b and font.i else '-Bold' if font.b else '-Oblique' if font.i else '')
                        align = cell.alignment.horizontal
                        style = ParagraphStyle('cell', fontName=face,fontSize=size,leading=size*1.15,textColor=color(font.color),alignment=TA_CENTER if align=='center' else TA_RIGHT if align=='right' or (align in (None,'general') and isinstance(cell.value,(int,float))) else TA_LEFT,splitLongWords=True)
                        # Preserve Excel's explicit lines in the fixed declaration/address blocks.
                        value = value.translate(str.maketrans({'\ufb00':'ff','\ufb01':'fi','\ufb02':'fl','\ufb03':'ffi','\ufb04':'ffl','\ufb05':'st','\ufb06':'st','\u00ad':''}))
                        inner_width = max(1, width-4)
                        layout_width = inner_width
                        fixed_lines = (sheet.title == 'Scomet Declaration' and cell.coordinate in ('C8','C9','C10','C11','C12','C13')) or (sheet.title == 'Invoice' and cell.coordinate in ('A2','A3'))
                        if fixed_lines:
                            layout_width = max(inner_width, max(stringWidth(line, face, size) for line in value.split('\n')) + 0.5)
                        x_scale = inner_width / layout_width
                        value = escape(value.replace('₹','INR ').replace('\x00','')).replace('\n','<br/>')
                        value = render_checkboxes(value, size, style.textColor)
                        if font.u: value = '<u>'+value+'</u>'
                        p = Paragraph(value,style)
                        _, h = p.wrap(layout_width,100000)
                        paragraphs[r,c] = (p,h,x_scale)
                        existing = sum(heights[k] for k in range(r,end_r+1))
                        if h+4 > existing: heights[end_r] += h+4-existing
                pw,ph = landscape(A4) if sheet.page_setup.orientation=='landscape' else A4
                margin = sheet.page_margins
                left,right,top,bottom = [float(v)*72 for v in (margin.left,margin.right,margin.top,margin.bottom)]
                total_w = sum(widths.values())
                scale = min(1,(pw-left-right)/max(1,total_w))
                if sheet.title != "Invoice":
                    scale = min(scale, (ph-top-bottom)/max(1,sum(heights.values())))
                available = (ph-top-bottom)/scale + 0.01
                # Break only between rows that do not cross a merged cell.
                groups=[]; start=r0
                while start<=r1:
                    end=start; used=heights[start]
                    while end<r1:
                        crosses=any(rr<=end<er for (rr,cc),(er,ec) in merges.items())
                        if not crosses and used+heights[end+1]>available: break
                        end+=1; used+=heights[end]
                    groups.append((start,end,used)); start=end+1
                for start,end,used in groups:
                    page_scale=min(scale,(ph-top-bottom)/max(1,used))
                    pdf.setPageSize((pw,ph)); pdf.saveState()
                    pdf.translate(left+(pw-left-right-total_w*page_scale)/2,ph-top)
                    pdf.scale(page_scale,page_scale)
                    xs={c0:0}; ys={start:0}
                    for c in range(c0,c1+1): xs[c+1]=xs[c]+widths[c]
                    for r in range(start,end+1): ys[r+1]=ys[r]-heights[r]
                    for r in range(start,end+1):
                        for c in range(c0,c1+1):
                            if (r,c) in covered or not heights[r] or not widths[c]: continue
                            cell=sheet.cell(r,c); er,ec=merges.get((r,c),(r,c))
                            x,y=xs[c],ys[er+1]; w,h=xs[ec+1]-x,ys[r]-y
                            if cell.fill.patternType=='solid':
                                pdf.setFillColor(color(cell.fill.fgColor)); pdf.rect(x,y,w,h,stroke=0,fill=1)
                            for side,coords in [('left',(x,y,x,y+h)),('right',(x+w,y,x+w,y+h)),('top',(x,y+h,x+w,y+h)),('bottom',(x,y,x+w,y))]:
                                edge=getattr(cell.border,side,None)
                                if edge and edge.style:
                                    pdf.setStrokeColor(color(edge.color)); pdf.setLineWidth(1.2 if edge.style in ('medium','thick','double') else .45); pdf.line(*coords)
                            if (r,c) in paragraphs:
                                p,th,x_scale=paragraphs[r,c]; vertical=cell.alignment.vertical
                                py=y+h-th-2 if vertical=='top' else y+2 if vertical in ('bottom',None) else y+(h-th)/2
                                pdf.saveState()
                                pdf.translate(x+2,py)
                                pdf.scale(x_scale,1)
                                p.drawOn(pdf,0,0)
                                pdf.restoreState()
                    pdf.restoreState(); pdf.showPage()
        pdf.save(); return output.getvalue()
    finally:
        workbook.close()
