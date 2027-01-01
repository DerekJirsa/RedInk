# Builds documents whose table style gives every region its own look, so that Word's PDF
# shows which region wins where. Run by experiment_table_styles.ps1 on a blank Word document.
import sys, zipfile, re

base, out = sys.argv[1], sys.argv[2]

def shd(c): return '<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % c
def region(kind, fill=None, rpr='', borders=''):
    tc = (('<w:tcBorders>%s</w:tcBorders>' % borders) if borders else '') + (shd(fill) if fill else '')
    return '<w:tblStylePr w:type="%s">%s<w:tblPr/><w:tcPr>%s</w:tcPr></w:tblStylePr>' % (
        kind, '<w:rPr>%s</w:rPr>' % rpr if rpr else '', tc)
def line(side, color='000000', sz=4, val='single'):
    return '<w:%s w:val="%s" w:sz="%d" w:space="0" w:color="%s"/>' % (side, val, sz, color)
GRID = ''.join(line(s) for s in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'])
def style(sid, regions, rpr='', fill=None, row=1, col=1, borders=GRID):
    return ('<w:style w:type="table" w:customStyle="1" w:styleId="%s"><w:name w:val="%s"/><w:basedOn w:val="TableNormal"/>'
            '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>%s'
            '<w:tblPr><w:tblStyleRowBandSize w:val="%d"/><w:tblStyleColBandSize w:val="%d"/><w:tblBorders>%s</w:tblBorders></w:tblPr>'
            '%s%s</w:style>') % (sid, sid, '<w:rPr>%s</w:rPr>' % rpr if rpr else '', row, col, borders,
                                '<w:tcPr>%s</w:tcPr>' % shd(fill) if fill else '', ''.join(regions))

COLORS = [('firstRow', 'FF0000'), ('lastRow', '0070C0'), ('firstCol', 'FFA500'), ('lastCol', '7030A0'),
          ('band1Horz', 'FFFF00'), ('band1Vert', '00B050'), ('nwCell', '000000'), ('neCell', '00FFFF'),
          ('swCell', 'FF00FF'), ('seCell', '7F3F00')]
second = [('band2Horz', 'FFC0CB'), ('band2Vert', '90EE90')]

def look(first_row, last_row, first_col, last_col, h_band, v_band):
    val = (0x20 if first_row else 0) | (0x40 if last_row else 0) | (0x80 if first_col else 0) | (0x100 if last_col else 0) | (0 if h_band else 0x200) | (0 if v_band else 0x400)
    return '<w:tblLook w:val="%04X" w:firstRow="%d" w:lastRow="%d" w:firstColumn="%d" w:lastColumn="%d" w:noHBand="%d" w:noVBand="%d"/>' % (
        val, first_row, last_row, first_col, last_col, not h_band, not v_band)

def para(text, rpr=''):
    return '<w:p><w:r>%s<w:t xml:space="preserve">%s</w:t></w:r></w:p>' % ('<w:rPr>%s</w:rPr>' % rpr if rpr else '', text)
def table(sid, lk, rows, cols, cell=None, width=1500):
    x = '<w:tbl><w:tblPr>%s<w:tblW w:w="0" w:type="auto"/>%s</w:tblPr><w:tblGrid>%s</w:tblGrid>' % (
        '<w:tblStyle w:val="%s"/>' % sid if sid else '', lk, '<w:gridCol w:w="%d"/>' % width * cols)
    for r in range(rows):
        x += '<w:tr>'
        for c in range(cols):
            tcpr, text, rpr = (cell(r, c) if cell else None) or ('', 'r%dc%d' % (r, c), '')
            x += '<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s</w:tcPr>%s</w:tc>' % (width, tcpr, para(text, rpr))
        x += '</w:tr>'
    return x + '</w:tbl>'

every = lambda fills: [region(k, c) for k, c in fills]
styles = (style('All', every(COLORS), fill='D9D9D9') + style('Both', every(COLORS + second), fill='D9D9D9')
    + style('Two', every([('band1Horz', 'FFFF00'), ('band1Vert', '00B050'), ('firstRow', 'FF0000')]), row=2, col=2)
    + style('Words', [region('firstRow', '404040', '<w:b/><w:color w:val="FFFFFF"/>'), region('firstCol', None, '<w:i/><w:color w:val="FF0000"/>'),
                      region('band1Horz', None, '<w:u w:val="single"/>')], rpr='<w:color w:val="00B050"/><w:sz w:val="28"/>')
    + style('Lines', [region('firstRow', borders=line('bottom', 'FF0000', 24)), region('lastRow', borders=line('top', '0070C0', 12, 'double')),
                      region('firstCol', borders=line('right', '00B050', 18)), region('band1Horz', borders=line('top', 'FF00FF', 12) + line('bottom', 'FF00FF', 12))]))

ON, OFF, USUAL = look(1, 1, 1, 1, 1, 1), look(0, 0, 0, 0, 0, 0), look(1, 0, 1, 0, 1, 0)
direct = lambda r, c: ((shd('00FFFF'), 'own fill', '') if (r, c) == (0, 1) else ('', 'own colour', '<w:color w:val="0070C0"/><w:b w:val="0"/><w:sz w:val="18"/>') if (r, c) == (0, 2)
                       else ('<w:tcBorders>%s</w:tcBorders>' % line('bottom', 'FFA500', 36), 'own line', '') if (r, c) == (2, 2) else None)
cases = [('every region, all on', table('All', ON, 6, 5)), ('second bands too', table('Both', ON, 6, 5)),
         ('all off', table('All', OFF, 4, 5)), ('usual look', table('Both', USUAL, 5, 4)),
         ('bands of two', table('Two', look(1, 0, 0, 0, 1, 1), 7, 6)), ('text, with direct formatting', table('Words', USUAL, 4, 3, direct)),
         ('lines', table('Lines', ON, 6, 4)), ('direct line', table('Lines', ON, 4, 4, direct)),
         ('no style, no borders', table('', USUAL, 2, 3))]
body = ''.join(para(name) + t for name, t in cases) + para('end')

src = zipfile.ZipFile(base)
with zipfile.ZipFile(out, 'w') as z:
    for n in src.namelist():
        data = src.read(n)
        if n == 'word/styles.xml':
            data = data.decode('utf-8').replace('</w:styles>', styles + '</w:styles>').encode('utf-8')
        if n == 'word/document.xml':
            x = data.decode('utf-8')
            x = x[:x.index('<w:body>') + 8] + body + x[x.index('<w:sectPr'):]
            data = x.encode('utf-8')
        z.writestr(n, data)
