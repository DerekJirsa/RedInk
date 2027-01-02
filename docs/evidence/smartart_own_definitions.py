# Which parts of a SmartArt diagram does Word draw from? Takes the document Word made with its
# default SmartArt layout (experiment_drawing_objects.ps1, smartart-default.docx) and writes
# variants of it with parts of our own; open each in Word and look.
#   python -I smartart_own_definitions.py <smartart-default.docx> <out folder>
# mine-default, mine-nodraw: our drawing part under one of Word's layout names, empty definitions.
# list, process, column, cycle: our own layout, style and colour definitions.
import os
import re
import sys
import zipfile

BASE, OUT = sys.argv[1], sys.argv[2]
os.makedirs(OUT, exist_ok=True)
D='http://schemas.openxmlformats.org/drawingml/2006/diagram'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
S='http://schemas.microsoft.com/office/drawing/2008/diagram'
U='urn:microsoft.com/office/officeart/2005/8/'
head='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
src=zipfile.ZipFile(BASE)
rels=src.read('word/_rels/document.xml.rels').decode()
rel=re.search(r'Id="(rId\d+)"[^>]*diagramDrawing',rels) or re.search(r'diagramDrawing"[^>]*Id="(rId\d+)"',rels)
drid=rel.group(1)
def drawn_by_us(name, layout, withdraw):
    items=['Alpha','Beta','Gamma']
    pts=f'<dgm:pt modelId="1000" type="doc"><dgm:prSet loTypeId="{U}layout/{layout}" qsTypeId="{U}quickstyle/simple1" csTypeId="{U}colors/accent1_2"/><dgm:spPr/></dgm:pt>'
    cx=''
    for i,t in enumerate(items):
        pts+=f'<dgm:pt modelId="{i+1}"><dgm:prSet phldrT="[Text]"/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>{t}</a:t></a:r></a:p></dgm:t></dgm:pt>'
        cx+=f'<dgm:cxn modelId="{2000+i}" srcId="1000" destId="{i+1}" srcOrd="{i}" destOrd="0"/>'
    ext=f'<dgm:extLst><a:ext uri="{S}"><dsp:dataModelExt xmlns:dsp="{S}" relId="{drid}" minVer="{D}"/></a:ext></dgm:extLst>' if withdraw else ''
    data=f'{head}<dgm:dataModel xmlns:dgm="{D}" xmlns:a="{A}"><dgm:ptLst>{pts}</dgm:ptLst><dgm:cxnLst>{cx}</dgm:cxnLst><dgm:bg/><dgm:whole/>{ext}</dgm:dataModel>'
    sp=''
    for i,t in enumerate(items):
        sp+=f'<dsp:sp modelId="{i+1}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="{200000+i*1700000}" y="1000000"/><a:ext cx="1500000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></dsp:spPr><dsp:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="2000"/><a:t>{t}</a:t></a:r></a:p></dsp:txBody></dsp:sp>'
    draw=f'{head}<dsp:drawing xmlns:dgm="{D}" xmlns:dsp="{S}" xmlns:a="{A}"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>{sp}</dsp:spTree></dsp:drawing>'
    parts={'word/diagrams/data1.xml':data,
      'word/diagrams/drawing1.xml':draw,
      'word/diagrams/layout1.xml':f'{head}<dgm:layoutDef xmlns:dgm="{D}" xmlns:a="{A}" uniqueId="{U}layout/{layout}"><dgm:layoutNode name="diagram"/></dgm:layoutDef>',
      'word/diagrams/quickStyle1.xml':f'{head}<dgm:styleDef xmlns:dgm="{D}" xmlns:a="{A}" uniqueId="{U}quickstyle/simple1"><dgm:styleLbl name="node1"/></dgm:styleDef>',
      'word/diagrams/colors1.xml':f'{head}<dgm:colorsDef xmlns:dgm="{D}" xmlns:a="{A}" uniqueId="{U}colors/accent1_2"><dgm:styleLbl name="node1"/></dgm:colorsDef>'}
    out=zipfile.ZipFile(os.path.join(OUT, f'{name}.docx'), 'w')
    for n in src.namelist():
        out.writestr(n, parts[n] if n in parts else src.read(n))
    out.close()
drawn_by_us('mine-default','default',True)
drawn_by_us('mine-nodraw','process1',False)

D='http://schemas.openxmlformats.org/drawingml/2006/diagram'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
head='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
src=zipfile.ZipFile(BASE)
ns=f'xmlns:dgm="{D}" xmlns:a="{A}" xmlns:r="{R}"'
def data(lay,items,arrows):
    pts=f'<dgm:pt modelId="1000" type="doc"><dgm:prSet loTypeId="urn:redink:layout:{lay}" qsTypeId="urn:redink:style:plain" csTypeId="urn:redink:colors:accent"/><dgm:spPr/></dgm:pt>'
    cx=''
    for i,t in enumerate(items):
        pts+=f'<dgm:pt modelId="{i+1}"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>{t}</a:t></a:r></a:p></dgm:t></dgm:pt>'
        pts+=f'<dgm:pt modelId="{100+i}" type="parTrans"><dgm:prSet/><dgm:spPr/></dgm:pt><dgm:pt modelId="{200+i}" type="sibTrans"><dgm:prSet/><dgm:spPr/></dgm:pt>'
        cx+=f'<dgm:cxn modelId="{2000+i}" srcId="1000" destId="{i+1}" srcOrd="{i}" destOrd="0" parTransId="{100+i}" sibTransId="{200+i}"/>'
    return f'{head}<dgm:dataModel {ns}><dgm:ptLst>{pts}</dgm:ptLst><dgm:cxnLst>{cx}</dgm:cxnLst><dgm:bg/><dgm:whole/></dgm:dataModel>'
node=('<dgm:layoutNode name="node" styleLbl="node1"><dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst><dgm:alg type="tx"/><dgm:shape type="{shape}" r:blip=""><dgm:adjLst/></dgm:shape><dgm:presOf axis="desOrSelf" ptType="node"/>'
      '<dgm:constrLst><dgm:constr type="tMarg" refType="primFontSz" fact="0.3"/><dgm:constr type="bMarg" refType="primFontSz" fact="0.3"/><dgm:constr type="lMarg" refType="primFontSz" fact="0.3"/><dgm:constr type="rMarg" refType="primFontSz" fact="0.3"/></dgm:constrLst>'
      '<dgm:ruleLst><dgm:rule type="primFontSz" val="5" fact="NaN" max="NaN"/></dgm:ruleLst></dgm:layoutNode>')
def arrow():
    return ('<dgm:forEach name="between" axis="followSib" ptType="sibTrans" cnt="1"><dgm:layoutNode name="sibTrans" styleLbl="sibTrans2D1">'
     '<dgm:alg type="conn"/><dgm:shape type="conn" r:blip=""><dgm:adjLst/></dgm:shape><dgm:presOf axis="self"/>'
     '<dgm:constrLst><dgm:constr type="h" refType="w" fact="0.62"/><dgm:constr type="connDist"/><dgm:constr type="begPad" refType="connDist" fact="0.22"/><dgm:constr type="endPad" refType="connDist" fact="0.22"/></dgm:constrLst><dgm:ruleLst/></dgm:layoutNode></dgm:forEach>')
def layout(lay,alg,params,shape,nw,nh,sp,arrows):
    p=''.join(f'<dgm:param type="{k}" val="{v}"/>' for k,v in params)
    con=(f'<dgm:constr type="w" for="ch" forName="node" refType="w" fact="{nw}"/><dgm:constr type="h" for="ch" forName="node" refType="h" fact="{nh}"/>'
         f'<dgm:constr type="primFontSz" for="ch" forName="node" op="equ" val="65"/>')
    if arrows: con+=f'<dgm:constr type="w" for="ch" ptType="sibTrans" refType="w" refFor="ch" refForName="node" fact="0.3"/><dgm:constr type="sp" refType="w" refFor="ch" refForName="node" fact="0.05"/>'
    else: con+=f'<dgm:constr type="sp" refType="w" refFor="ch" refForName="node" fact="{sp}"/>'
    if alg=='cycle': con+='<dgm:constr type="diam" refType="w"/>'
    return (f'{head}<dgm:layoutDef {ns} uniqueId="urn:redink:layout:{lay}"><dgm:title val=""/><dgm:desc val=""/><dgm:catLst/>'
     f'<dgm:layoutNode name="diagram"><dgm:varLst><dgm:dir/></dgm:varLst><dgm:alg type="{alg}">{p}</dgm:alg><dgm:shape r:blip=""><dgm:adjLst/></dgm:shape><dgm:presOf/>'
     f'<dgm:constrLst>{con}</dgm:constrLst><dgm:ruleLst/>'
     f'<dgm:forEach name="each" axis="ch" ptType="node">{node.format(shape=shape)}{arrow() if arrows else ""}</dgm:forEach></dgm:layoutNode></dgm:layoutDef>')
def lbl(name,fill,line,text):
    return f'<dgm:styleLbl name="{name}"><dgm:fillClrLst meth="repeat"><a:schemeClr val="{fill}"/></dgm:fillClrLst><dgm:linClrLst meth="repeat"><a:schemeClr val="{line}"/></dgm:linClrLst><dgm:effectClrLst/><dgm:txLinClrLst/><dgm:txFillClrLst meth="repeat"><a:schemeClr val="{text}"/></dgm:txFillClrLst><dgm:txEffectClrLst/></dgm:styleLbl>'
colors=f'{head}<dgm:colorsDef {ns} uniqueId="urn:redink:colors:accent"><dgm:title val=""/><dgm:desc val=""/><dgm:catLst/>{lbl("node1","accent1","lt1","lt1")}{lbl("sibTrans2D1","accent1","accent1","lt1")}</dgm:colorsDef>'
def sl(name,ln,fill):
    return f'<dgm:styleLbl name="{name}"><dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d><dgm:sp3d/><dgm:txPr/><dgm:style><a:lnRef idx="{ln}"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="{fill}"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></dgm:style></dgm:styleLbl>'
style=f'{head}<dgm:styleDef {ns} uniqueId="urn:redink:style:plain"><dgm:title val=""/><dgm:desc val=""/><dgm:catLst/><dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d><dgm:styleLbl name="node0"><dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d><dgm:sp3d/><dgm:txPr/></dgm:styleLbl>{sl("node1",2,1)}{sl("sibTrans2D1",0,1)}</dgm:styleDef>'
items=['Alpha','Beta','Gamma']
def run(name,lay):
    parts={'word/diagrams/data1.xml':data(name,items,False),'word/diagrams/layout1.xml':lay,'word/diagrams/quickStyle1.xml':style,'word/diagrams/colors1.xml':colors}
    out=zipfile.ZipFile(os.path.join(OUT, f'{name}.docx'), 'w')
    for n in src.namelist():
        if n=='word/diagrams/drawing1.xml': out.writestr(n,src.read(n)); continue
        s=parts.get(n)
        out.writestr(n, s if s else src.read(n))
    out.close()
run('list',layout('list','snake',[('grDir','tL'),('contDir','sameDir')],'rect','0.3','0.3','0.1',False))
run('process',layout('process','lin',[],'roundRect','0.28','0.4','0.1',True))
run('column',layout('column','lin',[('linDir','fromT')],'roundRect','0.9','0.2','0.06',False))
run('cycle',layout('cycle','cycle',[('stAng','0'),('spanAng','360')],'ellipse','0.25','0.35','0.1',False))
