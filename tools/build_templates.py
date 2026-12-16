#!/usr/bin/env python3
"""สร้างแม่แบบ Word (templates/memo.docx, templates/order.docx) ให้ครบทุกส่วนที่ Word ต้องการ

แม่แบบเก็บ: ขนาดกระดาษ ระยะขอบ สไตล์ทุกแบบ ตราครุฑ เลขหน้า (หน้า ๒ เป็นต้นไป) ฟอนต์ TH SarabunIT๙
ตัวแอปเติมเฉพาะเนื้อหาแทนย่อหน้า {{BODY}} โดยอ้างสไตล์ที่ตั้งไว้ที่นี่เท่านั้น
รัน:  python3 tools/build_templates.py
"""
import os
import struct
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TPL = os.path.join(ROOT, 'templates')
FONT = 'TH SarabunIT๙'


def tw(cm):  # เซนติเมตร → twip
    return round(cm * 1440 / 2.54)


def emu(cm):
    return round(cm * 360000)


# ระยะหน้า (ซม.) ตามแนวการจัดพิมพ์หนังสือราชการที่หน่วยงานใช้ทั่วไป
PAGE = dict(top=1.5, bottom=2.0, left=3.0, right=2.0)
TEXT_W = 21.0 - PAGE['left'] - PAGE['right']   # 16 ซม.
INDENT = 2.5                                    # ย่อหน้า 2.5 ซม.
SIGN_LEFT = 6.0                                 # กลุ่มลงนามจัดกึ่งกลางในช่วง 6–16 ซม.

NS = ('xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" '
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
      'xmlns:o="urn:schemas-microsoft-com:office:office" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
      'xmlns:v="urn:schemas-microsoft-com:vml" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:w10="urn:schemas-microsoft-com:office:word" '
      'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '
      'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
      'mc:Ignorable="w14"')
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

png = open(os.path.join(TPL, 'garuda.png'), 'rb').read()
GW, GH = struct.unpack('>II', png[16:24])


def rpr(size=16, bold=False):
    b = '<w:b/><w:bCs/>' if bold else ''
    return f'<w:rPr>{b}<w:sz w:val="{size * 2}"/><w:szCs w:val="{size * 2}"/></w:rPr>'


def pstyle(sid, name, ppr='', rp='', based='Normal', nxt=None, extra=''):
    nx = f'<w:next w:val="{nxt}"/>' if nxt else ''
    return (f'<w:style w:type="paragraph" w:customStyle="1" w:styleId="{sid}"><w:name w:val="{name}"/>'
            f'<w:basedOn w:val="{based}"/>{nx}<w:qFormat/>{extra}<w:pPr>{ppr}</w:pPr>{rp}</w:style>')


def cstyle(sid, name, rp):
    return (f'<w:style w:type="character" w:customStyle="1" w:styleId="{sid}"><w:name w:val="{name}"/>'
            f'<w:qFormat/>{rp}</w:style>')


SIGN = f'<w:keepNext/><w:keepLines/><w:ind w:left="{tw(SIGN_LEFT)}"/><w:jc w:val="center"/>'

STYLES = XML + f'''<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults>
<w:rPrDefault><w:rPr><w:rFonts w:ascii="{FONT}" w:eastAsia="{FONT}" w:hAnsi="{FONT}" w:cs="{FONT}"/>
<w:sz w:val="32"/><w:szCs w:val="32"/><w:lang w:val="th-TH" w:eastAsia="en-US" w:bidi="th-TH"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:widowControl/><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>
</w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:semiHidden/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
{pstyle("MemoTitle", "หัวบันทึกข้อความ", '<w:spacing w:line="851" w:lineRule="exact"/><w:jc w:val="center"/>', rpr(29, True))}
{pstyle("MemoHead", "หัวบันทึก บรรทัดเดียว", f'<w:tabs><w:tab w:val="right" w:pos="{tw(TEXT_W)}"/></w:tabs><w:spacing w:before="40"/>')}
{pstyle("MemoHeadNoDate", "หัวบันทึก ที่ วันที่", f'<w:tabs><w:tab w:val="left" w:pos="{tw(8)}"/><w:tab w:val="right" w:pos="{tw(TEXT_W)}"/></w:tabs><w:spacing w:before="40"/>')}
{pstyle("MemoSubject", "หัวบันทึก เรื่อง", f'<w:tabs><w:tab w:val="right" w:pos="{tw(TEXT_W)}"/></w:tabs><w:spacing w:before="40"/><w:ind w:left="{tw(1.25)}" w:hanging="{tw(1.25)}"/>')}
{pstyle("Salutation", "คำขึ้นต้น", '<w:spacing w:before="120"/>', nxt="Body")}
{pstyle("Body", "เนื้อความ", f'<w:spacing w:before="120"/><w:ind w:firstLine="{tw(INDENT)}"/><w:jc w:val="thaiDistribute"/>', nxt="Body")}
{pstyle("BodyLeft", "เนื้อความ ชิดซ้าย", f'<w:spacing w:before="120"/><w:ind w:firstLine="{tw(INDENT)}"/>', nxt="Body")}
{pstyle("ItemHead", "หัวข้อกลุ่ม", f'<w:keepNext/><w:spacing w:before="120"/><w:ind w:firstLine="{tw(INDENT)}"/>', rpr(16, True))}
{pstyle("Duty", "หน้าที่", f'<w:spacing w:before="60"/><w:ind w:firstLine="{tw(INDENT)}"/><w:jc w:val="thaiDistribute"/>')}
{pstyle("TableText", "ข้อความในตาราง", '<w:keepNext/><w:spacing w:before="0"/>')}
{pstyle("SignGap", "เว้นบรรทัดลงนาม", '<w:keepNext/>')}
{pstyle("SignName", "ชื่อผู้ลงนาม", SIGN)}
{pstyle("SignPos", "ตำแหน่งผู้ลงนาม", SIGN)}
{pstyle("SignDate", "สั่ง ณ วันที่", f'<w:keepNext/><w:spacing w:before="240"/><w:ind w:left="{tw(4.5)}"/>')}
{pstyle("OrderGaruda", "ตราครุฑ", '<w:jc w:val="center"/>')}
{pstyle("OrderTitle", "หัวคำสั่ง", '<w:keepNext/><w:jc w:val="center"/>', rpr(16, True))}
{pstyle("OrderRule", "เส้นคั่นหัวคำสั่ง", '<w:keepNext/><w:jc w:val="center"/>')}
{pstyle("PageNum", "เลขหน้า", '<w:spacing w:after="240"/><w:jc w:val="center"/>')}
{cstyle("HeadLabel", "ชื่อหัวข้อบันทึก", rpr(20, True))}
<w:style w:type="table" w:customStyle="1" w:styleId="PlainTable"><w:name w:val="ตารางไม่มีเส้น"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="140" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
</w:styles>'''

SETTINGS = XML + '''<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/>
<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
<w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>
<w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>
<w:compatSetting w:name="doNotFlipMirrorIndents" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/></w:compat>
<w:themeFontLang w:val="en-US" w:bidi="th-TH"/><w:decimalSymbol w:val="."/><w:listSeparator w:val=","/>
</w:settings>'''

FONTTABLE = XML + f'''<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:font w:name="{FONT}"><w:panose1 w:val="020B0500040200020003"/><w:charset w:val="00"/><w:family w:val="swiss"/><w:pitch w:val="variable"/></w:font>
</w:fonts>'''

WEBSETTINGS = XML + '<w:webSettings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:optimizeForBrowser/><w:allowPNG/></w:webSettings>'

HEADER_NUM = XML + f'''<w:hdr {NS}><w:p><w:pPr><w:pStyle w:val="PageNum"/></w:pPr><w:r><w:t xml:space="preserve">- </w:t></w:r><w:fldSimple w:instr=" PAGE \\* MERGEFORMAT "><w:r><w:t>๒</w:t></w:r></w:fldSimple><w:r><w:t xml:space="preserve"> -</w:t></w:r></w:p></w:hdr>'''
# หัวกระดาษหน้าแรกว่าง: ย่อบรรทัดให้เตี้ยมาก ไม่ให้ดันเนื้อหาหน้าแรกต่ำกว่าขอบบน 1.5 ซม. ใน Word
HEADER_EMPTY = XML + (f'<w:hdr {NS}><w:p><w:pPr><w:pStyle w:val="Normal"/><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>'
                      '<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p></w:hdr>')


def pic(cx, cy, pid):
    return ('<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            f'<pic:nvPicPr><pic:cNvPr id="{pid}" name="garuda.png"/><pic:cNvPicPr><a:picLocks noChangeAspect="1"/></pic:cNvPicPr></pic:nvPicPr>'
            '<pic:blipFill><a:blip r:embed="rIdGaruda"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
            '</pic:pic></a:graphicData></a:graphic>')


def garuda_anchor(h_cm):
    cy = emu(h_cm)
    cx = round(cy * GW / GH)
    return ('<w:r><w:rPr><w:noProof/></w:rPr><w:drawing>'
            '<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" '
            'behindDoc="0" locked="1" layoutInCell="1" allowOverlap="1">'
            '<wp:simplePos x="0" y="0"/>'
            '<wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>'
            '<wp:positionV relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionV>'
            f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
            '<wp:docPr id="1" name="ตราครุฑ" descr="ตราครุฑ"/>'
            '<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>'
            f'{pic(cx, cy, 1)}</wp:anchor></w:drawing></w:r>')


def garuda_inline(h_cm):
    cy = emu(h_cm)
    cx = round(cy * GW / GH)
    return ('<w:r><w:rPr><w:noProof/></w:rPr><w:drawing>'
            '<wp:inline distT="0" distB="0" distL="0" distR="0">'
            f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
            '<wp:docPr id="1" name="ตราครุฑ" descr="ตราครุฑ"/>'
            '<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>'
            f'{pic(cx, cy, 1)}</wp:inline></w:drawing></w:r>')


SECT = (f'<w:sectPr><w:headerReference w:type="default" r:id="rIdHdr1"/><w:headerReference w:type="first" r:id="rIdHdr2"/>'
        f'<w:pgSz w:w="11906" w:h="16838"/>'
        f'<w:pgMar w:top="{tw(PAGE["top"])}" w:right="{tw(PAGE["right"])}" w:bottom="{tw(PAGE["bottom"])}" '
        f'w:left="{tw(PAGE["left"])}" w:header="{tw(1.0)}" w:footer="{tw(1.0)}" w:gutter="0"/>'
        '<w:cols w:space="708"/><w:titlePg/><w:docGrid w:linePitch="435"/></w:sectPr>')

BODY_MARK = '<w:p><w:pPr><w:pStyle w:val="Body"/></w:pPr><w:r><w:t>{{BODY}}</w:t></w:r></w:p>'


def document(top):
    return XML + f'<w:document {NS}><w:body>{top}{BODY_MARK}{SECT}</w:body></w:document>'


MEMO_TOP = ('<w:p><w:pPr><w:pStyle w:val="MemoTitle"/></w:pPr>' + garuda_anchor(1.5) +
            '<w:r><w:t>บันทึกข้อความ</w:t></w:r></w:p>')
ORDER_TOP = '<w:p><w:pPr><w:pStyle w:val="OrderGaruda"/></w:pPr>' + garuda_inline(3.0) + '</w:p>'

CONTENT_TYPES = XML + '''<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="png" ContentType="image/png"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
<Override PartName="/word/webSettings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml"/>
<Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>
<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
<Override PartName="/word/header2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>'''

RELS = XML + '''<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>'''

DOC_RELS = XML + '''<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/webSettings" Target="webSettings.xml"/>
<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>
<Relationship Id="rIdHdr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
<Relationship Id="rIdHdr2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/>
<Relationship Id="rIdGaruda" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/garuda.png"/>
</Relationships>'''

CORE = XML + '''<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dc:title>{{TITLE}}</dc:title><dc:creator>WL เอกสาร AI</dc:creator><cp:lastModifiedBy>WL เอกสาร AI</cp:lastModifiedBy>
<dcterms:created xsi:type="dcterms:W3CDTF">{{NOW}}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">{{NOW}}</dcterms:modified>
</cp:coreProperties>'''

APP = XML + '''<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Office Word</Application><DocSecurity>0</DocSecurity><Company>โรงเรียนบ้านวังลึก(ยุวนาฏชนูทิศ)</Company><AppVersion>16.0000</AppVersion></Properties>'''


def build(name, top):
    path = os.path.join(TPL, name)
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', CONTENT_TYPES)
        z.writestr('_rels/.rels', RELS)
        z.writestr('word/_rels/document.xml.rels', DOC_RELS)
        z.writestr('word/document.xml', document(top))
        z.writestr('word/styles.xml', STYLES)
        z.writestr('word/settings.xml', SETTINGS)
        z.writestr('word/webSettings.xml', WEBSETTINGS)
        z.writestr('word/fontTable.xml', FONTTABLE)
        z.writestr('word/header1.xml', HEADER_NUM)
        z.writestr('word/header2.xml', HEADER_EMPTY)
        z.writestr('word/media/garuda.png', png)
        z.writestr('docProps/core.xml', CORE)
        z.writestr('docProps/app.xml', APP)
    print('wrote', path)


if __name__ == '__main__':
    build('memo.docx', MEMO_TOP)
    build('order.docx', ORDER_TOP)
