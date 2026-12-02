import zipfile, sys
W='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"'
def P(t, ppr='', rpr=''):
    return f'<w:p>{"<w:pPr>"+ppr+"</w:pPr>" if ppr else ""}<w:r>{"<w:rPr>"+rpr+"</w:rPr>" if rpr else ""}<w:t xml:space="preserve">{t}</w:t></w:r></w:p>'
def LI(t, lvl, num=1): return P(t, f'<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="{lvl}"/><w:numId w:val="{num}"/></w:numPr>')
def SECT(hdr, ftr, orient=False, extra='', title=False, start=None, fmt=None, typ=None):
    w,h=(16838,11906) if orient else (11906,16838)
    s='<w:sectPr>'
    for t,r in hdr: s+=f'<w:headerReference w:type="{t}" r:id="{r}"/>'
    for t,r in ftr: s+=f'<w:footerReference w:type="{t}" r:id="{r}"/>'
    if typ: s+=f'<w:type w:val="{typ}"/>'
    s+=f'<w:pgSz w:w="{w}" w:h="{h}"{" w:orient=\"landscape\"" if orient else ""}/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="709" w:footer="709" w:gutter="0"/>'
    if start or fmt: s+='<w:pgNumType'+(f' w:fmt="{fmt}"' if fmt else '')+(f' w:start="{start}"' if start else '')+'/>'
    if title: s+='<w:titlePg/>'
    return s+'</w:sectPr>'
img='<w:r><w:drawing><wp:inline><wp:extent cx="381000" cy="381000"/><wp:docPr id="1" name="Logo"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="l.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="381000" cy="381000"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
fld=lambda instr,res: f'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>{res}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
body=''
body+='<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent><w:p><w:pPr><w:pStyle w:val="TOCHeading"/></w:pPr><w:r><w:t>Mục lục</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Chương 1 Giới thiệu</w:t></w:r><w:r><w:tab/><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>'
body+='<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="1" w:name="_Toc1"/><w:r><w:t>Chương 1 Giới thiệu</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>'
body+='<w:p><w:r><w:t xml:space="preserve">Công ty </w:t></w:r><w:r><w:rPr><w:b/><w:color w:val="C00000"/></w:rPr><w:t>Hư Cấu</w:t></w:r><w:r><w:t xml:space="preserve"> có chú thích</w:t></w:r><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r><w:r><w:t xml:space="preserve"> và chú thích cuối</w:t></w:r><w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteReference w:id="1"/></w:r><w:r><w:t>.</w:t></w:r></w:p>'
body+='<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>Đoạn có nhận xét</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:t xml:space="preserve"> và </w:t></w:r><w:ins w:id="10" w:author="An" w:date="2026-01-01T00:00:00Z"><w:r><w:t>chèn</w:t></w:r></w:ins><w:del w:id="11" w:author="An" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>xóa</w:delText></w:r></w:del><w:r><w:t xml:space="preserve"> thay đổi.</w:t></w:r></w:p>'
body+='<w:p><w:r><w:t xml:space="preserve">Ngày: </w:t></w:r>'+fld('DATE \\@ "dd/MM/yyyy"','02/12/2026')+'<w:r><w:t xml:space="preserve"> xem </w:t></w:r>'+fld('REF _Toc1 \\h','Chương 1 Giới thiệu')+'<w:r><w:t xml:space="preserve"> và </w:t></w:r><w:hyperlink r:id="rIdLink"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>trang web</w:t></w:r></w:hyperlink></w:p>'
for i,(t,l) in enumerate([("Mục một",0),("Mục một a",1),("Mục một a i",2),("Mục hai",0),("Mục hai a",1)]): body+=LI(t,l)
for t in ["Chấm một","Chấm hai"]: body+=LI(t,0,2)
body+='<w:sdt><w:sdtPr><w:alias w:val="Tên"/><w:tag w:val="ten"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Điều khiển nội dung</w:t></w:r></w:p></w:sdtContent></w:sdt>'
inner='<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Lồng 1</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>Lồng 2</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
tc=lambda x,pr='': f'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{pr}</w:tcPr>{x}</w:tc>'
body+='<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="6000" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="8" w:color="FF0000"/><w:left w:val="single" w:sz="8"/><w:bottom w:val="single" w:sz="8"/><w:right w:val="single" w:sz="8"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>'
body+='<w:tr>'+tc(P("Gộp ngang"),'<w:gridSpan w:val="2"/>')+tc(P("C1"),'<w:vMerge w:val="restart"/><w:shd w:val="clear" w:fill="FFFF00"/>')+'</w:tr>'
body+='<w:tr>'+tc(P("A2"))+tc(inner+P(""))+tc(P(""),'<w:vMerge/>')+'</w:tr>'
body+='<w:tr>'+tc(P("A3"))+tc(P("B3"))+tc(P("C3"))+'</w:tr></w:tbl>'
body+='<w:p>'+img+'</w:p>'
body+='<w:p><w:r><w:t xml:space="preserve">Hộp văn bản: </w:t></w:r><w:r><w:pict><v:shape id="tb1" style="width:100pt;height:30pt" type="#_x0000_t202"><v:textbox><w:txbxContent><w:p><w:r><w:t>Chữ trong hộp</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>'
body+=P("Kết thúc section 1.")
body+='<w:p><w:pPr>'+SECT([("default","rIdH1"),("first","rIdH1f")],[("default","rIdF1")],title=True,fmt="lowerRoman",start=1)+'</w:pPr></w:p>'
body+='<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Chương 2 Khổ ngang</w:t></w:r></w:p>'+P("Nội dung khổ ngang.")
body+='<w:p><w:pPr>'+SECT([("default","rIdH2"),("even","rIdH2e")],[("default","rIdF2")],orient=True,start=1)+'</w:pPr></w:p>'
body+='<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Chương 3 Phụ lục</w:t></w:r></w:p>'+P("Phụ lục cuối.")
body+=SECT([],[],typ="nextPage")
doc=f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>{body}</w:body></w:document>'
hf=lambda tag,content: f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:{tag} {W}>{content}</w:{tag}>'
pg='<w:r><w:t xml:space="preserve">Trang </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
parts={'header1.xml':hf('hdr',P('Đầu trang S1')),'header2.xml':hf('hdr',P('Đầu trang đầu S1')),'footer1.xml':hf('ftr','<w:p>'+pg+'</w:p>'),
'header3.xml':hf('hdr',P('Đầu trang S2 lẻ')),'header4.xml':hf('hdr',P('Đầu trang S2 chẵn')),'footer2.xml':hf('ftr','<w:p><w:pPr><w:jc w:val="center"/></w:pPr>'+pg+'</w:p>')}
rels={'rIdH1':('header','header1.xml'),'rIdH1f':('header','header2.xml'),'rIdF1':('footer','footer1.xml'),'rIdH2':('header','header3.xml'),'rIdH2e':('header','header4.xml'),'rIdF2':('footer','footer2.xml'),
'rIdSt':('styles','styles.xml'),'rIdNum':('numbering','numbering.xml'),'rIdFn':('footnotes','footnotes.xml'),'rIdEn':('endnotes','endnotes.xml'),'rIdCm':('comments','comments.xml'),'rIdImg':('image','media/l.png'),'rIdSet':('settings','settings.xml')}
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
relx='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+''.join(f'<Relationship Id="{k}" Type="{R}{t}" Target="{g}"/>' for k,(t,g) in rels.items())+f'<Relationship Id="rIdLink" Type="{R}hyperlink" Target="https://example.invalid/" TargetMode="External"/></Relationships>'
CT='application/vnd.openxmlformats-officedocument.wordprocessingml.'
ct='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
ct+=f'<Override PartName="/word/document.xml" ContentType="{CT}document.main+xml"/><Override PartName="/word/styles.xml" ContentType="{CT}styles+xml"/><Override PartName="/word/numbering.xml" ContentType="{CT}numbering+xml"/><Override PartName="/word/footnotes.xml" ContentType="{CT}footnotes+xml"/><Override PartName="/word/endnotes.xml" ContentType="{CT}endnotes+xml"/><Override PartName="/word/comments.xml" ContentType="{CT}comments+xml"/><Override PartName="/word/settings.xml" ContentType="{CT}settings+xml"/>'
for n in parts: ct+=f'<Override PartName="/word/{n}" ContentType="{CT}{"header" if n.startswith("header") else "footer"}+xml"/>'
ct+='</Types>'
styles=f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles {W}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="26"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/></w:style><w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/></w:style><w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style><w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style><w:style w:type="character" w:styleId="EndnoteReference"><w:name w:val="endnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style><w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/></w:style></w:styles>'
lvl=lambda i,fmt,txt: f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/><w:lvlText w:val="{txt}"/><w:pPr><w:ind w:left="{720*(i+1)}" w:hanging="360"/></w:pPr></w:lvl>'
numbering=f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering {W}><w:abstractNum w:abstractNumId="0">{lvl(0,"decimal","%1.")}{lvl(1,"lowerLetter","%2)")}{lvl(2,"lowerRoman","%3.")}</w:abstractNum><w:abstractNum w:abstractNumId="1">{lvl(0,"bullet","•")}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>'
fn=lambda tag: f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:{tag}s {W}><w:{tag} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:{tag}><w:{tag} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:{tag}><w:{tag} w:id="1"><w:p><w:r><w:t>Nội dung {tag} hư cấu.</w:t></w:r></w:p></w:{tag}></w:{tag}s>'
comments=f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments {W}><w:comment w:id="0" w:author="Bình" w:date="2026-01-01T00:00:00Z" w:initials="B"><w:p><w:r><w:t>Xem lại đoạn này.</w:t></w:r></w:p></w:comment></w:comments>'
settings=f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings {W}><w:evenAndOddHeaders/></w:settings>'
png=bytes.fromhex('89504e470d0a1a0a0000000d4948445200000001000000010806000000'+'1f15c4890000000d49444154789c63f8cf000003010100c9fe92ef0000000049454e44ae426082')
z=zipfile.ZipFile(sys.argv[1],'w',zipfile.ZIP_DEFLATED)
z.writestr('[Content_Types].xml',ct)
z.writestr('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
z.writestr('word/_rels/document.xml.rels',relx); z.writestr('word/document.xml',doc)
for n,c in parts.items(): z.writestr('word/'+n,c)
z.writestr('word/styles.xml',styles); z.writestr('word/numbering.xml',numbering); z.writestr('word/footnotes.xml',fn('footnote')); z.writestr('word/endnotes.xml',fn('endnote')); z.writestr('word/comments.xml',comments); z.writestr('word/settings.xml',settings); z.writestr('word/media/l.png',png)
z.close()
