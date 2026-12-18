"""Inspect and patch selected WordprocessingML objects. Python 3.9+, lxml."""
import argparse, copy, hashlib, json, math, re, sys
from pathlib import Path
from zipfile import ZipFile
from collections import Counter
from lxml import etree as ET

W="{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R="{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
M="{http://schemas.openxmlformats.org/officeDocument/2006/math}"
DOC="word/document.xml"
def readxml(z,key):
    return ET.fromstring(z.read(key),ET.XMLParser(resolve_entities=False,no_network=True))
def local(tag):
    return tag.rsplit("}",1)[-1]
def val(e,key="val",default=None):
    return e.get(W+key,default) if e is not None else default
def yes(e):
    return e is not None and val(e,default="1") not in ("0","false","off")
def get(e,path):
    return e.find("/".join(W+t for t in path.split("/"))) if e is not None else None
def num(x,d=0):
    try:return float(x)
    except (ValueError,TypeError):return d
def txt(e):
    return "".join((t.text or "") if t.tag==W+"t" else "\t" if t.tag==W+"tab" and t.getparent().tag==W+"r" else "\n" if t.tag==W+"br" else "" for t in e.iter())
def hashfile(p):
    return hashlib.sha256(p.read_bytes()).hexdigest()
def check(ok,msg):
    if not ok:raise ValueError(msg)
def require_keys(d,allowed):
    check(isinstance(d,dict),"对象应为 JSON 字典")
    check(set(d)<=set(allowed.split()),"未知字段 "+str(set(d)-set(allowed.split())))
def fmtline(d):
    if "line" not in d:return "未显式设置"
    line=num(d["line"])
    mode=d.get("lineRule","auto")
    return f"{line/240:g}倍" if mode=="auto" else f"{mode} {line/20:g}pt"
def pspace(d,k):
    if d.get(k+"Autospacing") in ("1","true","on"):return "auto"
    if k+"Lines" in d:return f'{num(d[k+"Lines"])/100:g}行'
    return f'{num(d[k])/20:g}pt' if k in d else None
def fmtattrs(nodes,tag):
    d={}
    for pr in nodes:
        e=get(pr,tag)
        if e is not None:d.update({local(k):v for k,v in e.attrib.items()})
    return d
def prop(nodes,tag,default=None):
    return next((val(get(n,tag),default="1") for n in reversed(nodes) if get(n,tag) is not None),default)
def styles(z):
    if 'word/styles.xml' not in z.namelist():return {},None,None,None
    root=readxml(z,"word/styles.xml")
    st={val(e,"styleId"):e for e in root.findall(W+"style")}
    default=next((k for k,e in st.items() if val(e,"type")=="paragraph" and val(e,"default") in ("1","true","on")),None)
    return st,default,get(root,"docDefaults/pPrDefault/pPr"),get(root,"docDefaults/rPrDefault/rPr")
def lineage(st,s):
    ids=[]
    while s in st and s not in ids:
        ids.append(s);s=val(get(st[s],"basedOn"))
    return [st[k] for k in reversed(ids)]
def paraginfo(i,p,styledata,preview):
    st,default,pdefault,rdefault=styledata
    sid=val(get(p,"pPr/pStyle")) or default; chain=lineage(st,sid)
    props=[pdefault]+[get(x,"pPr") for x in chain]+[get(p,"pPr")]
    sg=fmtattrs(props,"spacing");ind=fmtattrs(props,"ind")
    units=Counter();weights=Counter()
    for r in p.iter(W+"r"):
        length=sum(len(t.text or "") for t in r.findall(W+"t"))
        if not length:continue
        ch=lineage(st,val(get(r,"rPr/rStyle")))
        rg=[rdefault]+[get(x,"rPr") for x in chain+ch]+[get(r,"rPr")]
        pt=prop(rg,"sz")
        f=fmtattrs(rg,"rFonts")
        ea=f.get("eastAsia") or f.get("eastAsiaTheme") or "?"
        we=f.get("ascii") or f.get("asciiTheme") or "?"
        code=("%gpt"%(num(pt)/2) if pt else "?")+" "+ea+"/"+we
        if prop(rg,"vertAlign") in ("superscript","subscript"):code+=" "+prop(rg,"vertAlign")
        units[code]+=length
        weights[prop(rg,"b","inherit")]+=length
    t=txt(p)
    return dict(id=i,style=val(get(st.get(sid),"name")) or sid,outline=prop(props,"outlineLvl"),
        numbering=val(get(p,"pPr/numPr/numId")),sample=t[:preview],nonspace=len(re.sub(r"\s","",t)),
        han=len(re.findall(r"[\u3400-\u9fff\U00020000-\U0002FA1F]",t)),font_candidates=dict(units.most_common()),bold_candidates=dict(weights),
        line=fmtline(sg),before=pspace(sg,"before"),after=pspace(sg,"after"),indent_raw=ind,
        align=prop(props,"jc"),keep_next=prop(props,"keepNext"),page_before=prop(props,"pageBreakBefore"),
        drawings=len(list(p.iter(W+"drawing"))),math=len(list(p.iter(M+"oMath"))))
def borders(e):
    if e is None:return {}
    return {local(x.tag):[val(x),num(val(x,"sz"))/8] for x in e if isinstance(x.tag,str)}
def tblinfo(i,t,preview,limit):
    rows=t.findall(W+"tr");cells=list(t.iter(W+"tc"))
    grid=get(t,"tblGrid")
    width=sum(num(val(c,"w")) for c in grid.findall(W+"gridCol")) if grid is not None else 0
    return dict(id=i,grid_mm=round(width*25.4/1440,2),estimated_limit_mm=round(limit*25.4/1440,2) if limit else None,possible_overflow=width>limit+3 if limit else None,sample=txt(rows[0])[:preview] if rows else "",rows=len(rows),
        columns_mm=[round(num(val(c,"w"))*25.4/1440,2) for c in grid.findall(W+"gridCol")] if grid is not None else [],
        repeat_rows=[j for j,r in enumerate(rows,1) if yes(get(r,"trPr/tblHeader"))],
        table_borders=borders(get(t,"tblPr/tblBorders")),
        cell_border_variants=dict(Counter(json.dumps(borders(get(c,"tcPr/tcBorders")),sort_keys=True) for c in cells)),
        merged=any(get(c,'tcPr/'+k) is not None for c in cells for k in ("gridSpan","hMerge","vMerge")),
        nested=len(t.findall(".//"+W+"tbl")),row_exceptions=len(t.findall(".//"+W+"tblPrEx")))
def objects(root):
    b=get(root,"body")
    check(b is not None,"仅支持普通 Transitional DOCX，严格 OOXML 或其他格式请用原生编辑器")
    ps=b.findall(W+"p")
    ts=b.findall(W+"tbl")
    ss=[get(p,"pPr/sectPr") for p in ps if get(p,"pPr/sectPr") is not None]
    if get(b,"sectPr") is not None:ss.append(get(b,"sectPr"))
    return ps,ts,ss
def table_limit(table):
    # A section's settings live at its end.
    s=None
    for k in table.itersiblings():
        s=k if k.tag==W+'sectPr' else get(k,'pPr/sectPr')
        if s is not None:break
    if s is None:return None
    m=get(s,"pgMar");sz=get(s,"pgSz");cols=get(s,"cols")
    if m is None or sz is None or num(val(cols,"num"),1)>1 or (cols is not None and len(cols)>1):return None
    indent=get(table,'tblPr/tblInd')
    w=num(val(sz,"w"))-sum(num(val(m,k)) for k in ("left","right","gutter"))
    if val(indent,"type")=="dxa":w-=max(0,num(val(indent,"w")))
    return w if w>0 else None
def inspect(z,path,root,preview):
    ps,ts,ss=objects(root);st=styles(z)
    hdr={}
    for f in z.namelist():
        if re.fullmatch(r"word/(header|footer)\d*\.xml",f):
            x=readxml(z,f);hdr[f]={"preview":txt(x)[:preview],"PAGE":any(re.search(r"\bPAGE\b",e.text or "") for e in x.iter(W+"instrText")) or any(re.search(r"\bPAGE\b",val(e,'instr','')) for e in x.iter(W+'fldSimple'))}
    sdata=[]
    for j,sec in enumerate(ss,1):
        m=get(sec,"pgMar");sz=get(sec,"pgSz");pn=get(sec,"pgNumType")
        mm=lambda t:{local(k):round(num(v)*25.4/1440,2) for k,v in t.attrib.items() if local(k) in ("left","right","top","bottom","gutter","header","footer","w","h")} if t is not None else {}
        sdata.append(dict(id=j,page_mm=mm(sz),margins_mm=mm(m),break_type=val(get(sec,"type")),orientation=val(sz,"orient"),page_format=val(pn,"fmt"),start=val(pn,"start"),first=bool(yes(get(sec,"titlePg"))),links=[(local(a.tag),val(a,'type'),a.get(R+'id')) for a in sec if a.tag in (W+"footerReference",W+"headerReference")]))
    ins=[e.text or "" for e in root.iter(W+'instrText')]+[val(e,'instr','') for e in root.iter(W+'fldSimple')]
    names={val(e,'name') for e in root.iter(W+'bookmarkStart')}
    fields=Counter(t.strip().split()[0] for t in ins if t.strip())
    missing=sorted({m[1] for t in ins if (m:=re.match(r'(?i)^\s*(?:REF|PAGEREF|NOTEREF)\s+"?([\w-]+)',t)) and m[1] not in names})
    return dict(sha256=hashfile(path),sections=sdata,headers_footers=hdr,fields=fields,possible_broken_refs=missing,
        media_count=sum(k.startswith("word/media/") and not k.endswith('/') for k in z.namelist()),
        other_parts=[f for f in z.namelist() if re.match(r'word/(comments|footnotes|endnotes|embeddings|charts)',f)],
        counts={x:len(list(root.iter(W+x))) for x in ("drawing","pict","sdt","ins","del","txbxContent","hyperlink","bookmarkStart")},
        body_paragraphs=[paraginfo(i,p,st,preview) for i,p in enumerate(ps,1)],
        body_tables=[tblinfo(i,t,preview,table_limit(t)) for i,t in enumerate(ts,1)])
# Preserve existing elements and insert new properties in schema order.
ORDER={
"pPr":"pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange",
"rPr":"rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange",
"tblPr":"tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription tblPrChange",
"tcPr":"cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark headers cellIns cellDel cellMerge tcPrChange",
"trPr":"cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader tblCellSpacing jc hidden ins del trPrChange"}
def node(e,tag,**attrs):
    a=get(e,tag)
    if a is None:
        a=ET.Element(W+tag);order=ORDER.get(local(e.tag),"").split()
        pos=0 if tag in ("pPr","rPr","tblPr","tcPr","trPr") else len(e)
        if tag=="trPr" and get(e,'tblPrEx') is not None:pos=1
        if tag in order:
            pos=next((j for j,c in enumerate(e) if isinstance(c.tag,str) and local(c.tag) in order and order.index(local(c.tag))>order.index(tag)),len(e))
        e.insert(pos,a)
    for k,v in attrs.items():a.set(W+k,str(v))
    return a
def rmattrs(e,keys):
    for k in keys.split():e.attrib.pop(W+k,None)
def ids(s,n):
    if isinstance(s,int):s=str(s)
    check(isinstance(s,str) and bool(s),"编号应为整数或范围如 2,5-7")
    out=[]
    for token in s.split(","):
        m=re.fullmatch(r"(\d+)(?:-(\d+))?",token.strip())
        check(m is not None,"错误范围 "+token)
        lo=int(m[1]);hi=int(m[2] or m[1]);check(1<=lo<=hi<=n,"编号越界 "+token)
        out.extend(range(lo,hi+1))
    check(len(set(out))==len(out),"重复选择")
    return out
def number(x,low,high):
    check(type(x) in (int,float) and low<=x<=high and math.isfinite(x),"无效数值 "+repr(x))
    return x
def flag(x):
    check(type(x)==bool,"布尔值应为 true 或 false")
    return int(x)
def font(pr,a):
    if "east" in a or "latin" in a:
        f=node(pr,"rFonts")
        if "east" in a:rmattrs(f,"eastAsiaTheme");f.set(W+"eastAsia",a["east"])
        if "latin" in a:
            rmattrs(f,"asciiTheme hAnsiTheme")
            for key in ('ascii','hAnsi'):f.set(W+key,a["latin"])
    if "pt" in a:
        size=number(a["pt"],1,1638)*2
        check(size==round(size),"字号应是半磅的整数倍")
        node(pr,"sz",val=round(size))
    if "bold" in a:node(pr,"b",val=flag(a["bold"]))
def parset(p,a):
    require_keys(a,"east latin pt bold align before after times exact first keep_next keep_lines page_before widow grid")
    check(not ("times" in a and "exact" in a),"倍数与固定值不能同时设置")
    check(not any(p.find('.//'+W+k) is not None for k in ['sdt','ins','del','moveFrom','moveTo','pPrChange','rPrChange','txbxContent','subDoc','altChunk']),"含控件、修订、文本框等复杂内容，需定点处理")
    pr=node(p,"pPr")
    if "align" in a:
        check(a["align"] in ["left","center","right","both"],"未知对齐")
        node(pr,"jc",val=a["align"])
    for key,t in [("keep_next","keepNext"),("keep_lines","keepLines"),("page_before","pageBreakBefore"),("widow","widowControl"),("grid","snapToGrid")]:
        if key in a:node(pr,t,val=flag(a[key]))
    for k in ("before","after"):
        if k in a:
            sp=node(pr,"spacing");rmattrs(sp,k+"Lines")
            sp.set(W+k+"Autospacing","0");sp.set(W+k,str(round(20*number(a[k],0,1000))))
    if "times" in a:node(pr,"spacing",line=round(240*number(a["times"],0.1,10)),lineRule="auto")
    if "exact" in a:node(pr,"spacing",line=round(20*number(a["exact"],1,1000)),lineRule="exact")
    if "first" in a:
        ind=node(pr,'ind');rmattrs(ind,"hanging hangingChars firstLineChars")
        ind.set(W+"firstLine",str(round(20*number(a["first"],0,500))))
    if not set(a)&{"pt","east","latin","bold"}:return
    for r in p.iter(W+"r"):
        if get(r,'t') is None or any(r.find('.//'+W+k) is not None for k in ("fldChar","drawing","pict","object","instrText","sym")):continue
        if get(r,"rPr/rStyle") is not None or get(r,"rPr/vertAlign") is not None:continue
        font(node(r,"rPr"),a)
def simpletable(t,a):
    require_keys(a,"id headers outer inner repeat cant_split clear_fill widths_mm header_text body_text auto_height keep_table column_align")
    rows=t.findall(W+"tr");h=a["headers"]
    check(type(h)==int and 1<=h<len(rows),"核实表头行数")
    for tag in ("tbl","sdt","gridSpan","vMerge","hMerge","del","ins","tcPrChange","trPrChange","tblPrChange","txbxContent","drawing","pict","object","tblpPr","gridBefore","gridAfter","tblCellSpacing"):
        check(t.find(".//"+W+tag) is None,"复杂表格须单独处理，检测到 "+tag)
    check(t.find(".//"+M+"oMath") is None,"公式表请单独处理")
    check(len({len(r.findall(W+"tc")) for r in rows})==1 and len(rows[0].findall(W+"tc"))>1,"仅支持规则多列表")
    # Arbitrary multi-tier grouping requires partial rules, so use a single repeating header.
    check(h==1,"多层表头需要人工判断局部横线，请定点编辑")
    aligns=a.get("column_align")
    if aligns is not None:
        check(isinstance(aligns,list) and len(aligns)==len(rows[0].findall(W+'tc')),"表身对齐方式应逐列设置")
        check(all(k in (None,'left','right','center','both') for k in aligns),"无效的列对齐")
    outer=number(a["outer"],0.25,12)*8;inner=number(a["inner"],0.25,12)*8
    check(outer>inner and int(outer)==outer and int(inner)==inner,"线宽单位为 1/8 磅，外线应粗于内线")
    def line(box,k,size):
        if size:node(box,k,val="single",sz=int(size),color="000000",space="0")
        else:node(box,k,val="nil")
    def wipe(e,tag):
        if e is None:return
        for x in e.findall(W+tag):e.remove(x)
    pr=node(t,"tblPr")
    if "widths_mm" in a:
        grid=get(t,"tblGrid")
        check(grid is not None,"缺少网格")
        cols=grid.findall(W+"gridCol")
        sizes=[round(number(k,1,1000)*1440/25.4) for k in a["widths_mm"]]
        check(len(cols)==len(sizes)==len(rows[0].findall(W+"tc")),"列数和列宽不匹配")
        limit=table_limit(t)
        check(limit is not None,"不能推断单栏版心，请逐表手动检查可用宽度")
        check(sum(sizes)<=limit+len(sizes)/2+1,"指定列宽超过本节估算版心")
        node(pr,"tblW",type="dxa",w=sum(sizes));node(pr,"tblLayout",type="fixed")
        for col,width in zip(cols,sizes):col.set(W+"w",str(width))
        for row in rows:
            for cell,width in zip(row.findall(W+"tc"),sizes):
                node(node(cell,"tcPr"),"tcW",type="dxa",w=width)
    wipe(pr,"tblBorders");tb=node(pr,"tblBorders")
    for k in ("top","left","bottom","right","insideH","insideV"):line(tb,k,outer if k in ("top","bottom") else 0)
    clear=flag(a.get("clear_fill",False))
    if clear:node(pr,"shd").attrib.clear();node(pr,"shd",val="clear",fill="auto")
    for j,tr in enumerate(rows):
        ex=get(tr,"tblPrEx");wipe(ex,"tblBorders")
        if clear:wipe(ex,"shd")
        trpr=node(tr,"trPr")
        if flag(a.get("auto_height",False)):wipe(trpr,"trHeight")
        node(trpr,"tblHeader",val=int(j<h and flag(a.get("repeat",True))))
        if "cant_split" in a:node(trpr,"cantSplit",val=flag(a["cant_split"]))
        for colnum,tc in enumerate(tr.findall(W+"tc")):
            props=dict(a.get("header_text" if j<h else "body_text",{}))
            if aligns and j>=h and aligns[colnum]:props["align"]=aligns[colnum]
            if flag(a.get("keep_table",False)):props["keep_next"]=j<len(rows)-1
            if props:
                for p in tc.findall(W+"p"):parset(p,props)
            cp=node(tc,"tcPr");wipe(cp,"tcBorders")
            b=node(cp,"tcBorders")
            for k in ("top","left","bottom","right","insideH","insideV"):
                size=outer if (k=="top" and j==0) or (k=="bottom" and j==len(rows)-1) else inner if (k=="bottom" and j==h-1) or (k=="top" and j==h) else 0
                line(b,k,size)
            if clear:
                node(cp,"shd").attrib.clear()
                node(cp,"shd",val="clear",fill="auto")
def section(sec,a):
    require_keys(a,"id top bottom left right gutter header footer")
    m=get(sec,"pgMar")
    check(m is not None,"该节未显式定义页边距，须检查继承")
    for k,v in a.items():
        if k!="id":m.set(W+k,str(round(number(v,0,500)*1440/25.4)))
    sz=get(sec,"pgSz")
    if sz is not None:
        for side,which in [("w",("left","right","gutter")),("h",("top","bottom"))]:
            check(num(val(sz,side))>sum(num(val(m,k)) for k in which),"版心无剩余空间")
def fingerprint(root):
    keys=("t","delText","instrText","fldSimple","fldChar","bookmarkStart","bookmarkEnd","br","tab","footnoteReference","endnoteReference","drawing","object","sectPr","tr","tc","gridSpan","vMerge","hyperlink","p")
    result=[]
    for e in root.iter():
        if not isinstance(e.tag,str):continue
        if e.tag==M+"t":result.append(("math",e.text))
        elif e.tag in (W+k for k in keys):
            if e.tag==W+"tab" and e.getparent().tag!=W+"r":continue
            result.append((e.tag,e.text if local(e.tag) in ("t","delText","instrText") else None,sorted(e.attrib.items())))
    return result
def apply(z,p,root,plan,out):
    require_keys(plan,"sha256 sections paragraphs tables")
    check(hashfile(p)==plan.get("sha256"),"计划与源文件不匹配，请重新 inspect")
    check(out.suffix.lower()=='.docx' and not out.exists() and p.resolve()!=out.resolve(),"需另存为不存在的 .docx")
    check(not any(n.lower().startswith("_xmlsignatures/") for n in z.namelist()),"检测到数字签名，禁止无声破坏签名")
    if 'word/settings.xml' in z.namelist():
        cfg=readxml(z,'word/settings.xml')
        check(not yes(get(cfg,'trackRevisions')) and val(get(cfg,'documentProtection'),'enforcement') not in ('1','true','on'),"启用了修订或保护，请使用原生流程")
    ps,ts,ss=objects(root);before=fingerprint(root)
    order=[("sections",ss),("paragraphs",ps),("tables",ts)]
    total=0
    for name,objs in order:
        seen=set()
        for item in plan.get(name,[]):
            if name=="paragraphs":require_keys(item,"id set")
            for i in ids(item["id"],len(objs)):
                check(i not in seen,"请合并同一对象的修改 "+name+str(i));seen.add(i)
                if name=="paragraphs":parset(objs[i-1],item["set"])
                elif name=="tables":simpletable(objs[i-1],item)
                else:section(objs[i-1],item)
                total+=1
    check(total,"没有选择任何对象")
    data=ET.tostring(root,encoding="UTF-8",xml_declaration=True,standalone=True)
    check(before==fingerprint(ET.fromstring(data)),"文本或结构发生意外变化")
    with ZipFile(out,'x') as result:
        for f in z.infolist():result.writestr(copy.copy(f),data if f.filename==DOC else z.read(f))
    with ZipFile(out) as result:
        check(result.testzip() is None and all(z.read(n)==result.read(n) for n in z.namelist() if n!=DOC),"包校验异常，勿交付")
    over=[j for j,t in enumerate(ts,1) if tblinfo(j,t,0,table_limit(t))["possible_overflow"]]
    return dict(objects=total,output=str(out),sha256=hashfile(out),check_table_widths=over,next="核对样式、编号、引用，更新目录并渲染检查全部页面")
def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument("mode",choices=["inspect","apply"])
    ap.add_argument("source",type=Path)
    ap.add_argument("--plan",type=Path)
    ap.add_argument("--out",type=Path,help="New JSON report or DOCX file; never overwrite")
    ap.add_argument("--preview",type=int,default=32,help="Preview characters per paragraph, 0 for no text")
    args=ap.parse_args()
    check(args.source.suffix.lower()==".docx","请先准备 .docx 工作副本")
    with ZipFile(args.source) as z:
        check(len(z.namelist())==len(set(z.namelist())),"压缩包有重复文件，先核查")
        root=readxml(z,DOC)
        if args.mode=="inspect":
            check(args.plan is None and 0<=args.preview<=512,"inspect 仅接受预览长度 0–512 和输出")
            result=inspect(z,args.source,root,args.preview)
            if args.out:
                check(args.out.suffix.lower()==".json","检查报告须用 .json")
                with args.out.open("x",encoding="utf-8") as f:json.dump(result,f,ensure_ascii=False,indent=2)
                print(args.out);return
        else:
            check(args.out and args.plan,"apply 需要 --plan 与 --out")
            result=apply(z,args.source,root,json.loads(args.plan.read_text(encoding="utf-8-sig")),args.out)
    print(json.dumps(result,ensure_ascii=False,indent=2))
if __name__=="__main__":
    if hasattr(sys.stdout,"reconfigure"):sys.stdout.reconfigure(encoding="utf8")
    main()
