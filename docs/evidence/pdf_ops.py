"""Prints the text positions, font sizes, filled rectangles and lines of a PDF, in points from the
top left of the page. Enough for the PDFs Word and RedInk write; not a general reader.  python pdf_ops.py FILE"""
import re, sys, zlib

data = open(sys.argv[1], 'rb').read()
for raw in re.findall(rb'stream\r?\n(.*?)\r?\nendstream', data, re.S):
    try:
        ops = zlib.decompress(raw).decode('latin-1')
    except zlib.error:
        ops = raw.decode('latin-1')  # RedInk leaves its pages uncompressed
    if ' Tf' not in ops:
        continue
    page = 792.0
    size, width, args, colour = 0.0, 1.0, [], ''
    start = (0.0, 0.0)
    for token in re.findall(r'\[[^\]]*\]|\((?:\\.|[^\\)])*\)|<[0-9A-Fa-f]*>|/?[^\s\[\]()<>/]+', ops):
        if re.fullmatch(r'-?[\d.]+', token) or token[0] in '([</':
            args.append(token)
            continue
        n = [float(a) for a in args if re.fullmatch(r'-?[\d.]+', a)]
        if token == 'Tf':
            size = n[-1]
        elif token == 'Tm':
            start = (n[4], n[5])
            scale = n[3]
        elif token == 'Td':
            start = (n[-2], n[-1])
        elif token in ('Tj', 'TJ'):
            print(f'text x={start[0]:.2f} base={page - start[1]:.2f} size={size} {args[-1]}')
        elif token == 're':
            print(f'rect x={n[0]:.2f} top={page - n[1] - n[3]:.2f} w={n[2]:.2f} h={n[3]:.2f} {colour}')
        elif token == 'w':
            width = n[-1]
        elif token == 'm':
            start = (n[0], n[1])
        elif token == 'l':
            print(f'line x={start[0]:.2f}..{n[0]:.2f} y={page - n[1]:.2f} width={width} {colour}')
            start = (n[0], n[1])
        elif token == 'rg':
            colour = 'rgb ' + ' '.join(f'{v:.2f}' for v in n)
        elif token in ('g', 'G'):
            colour = f'grey {n[-1]:.2f}'
        args = []
