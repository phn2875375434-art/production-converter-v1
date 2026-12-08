"""A4 portrait production workbooks: one complete order per sheet, grayscale."""
from io import BytesIO
import math,zipfile,unicodedata
import xml.etree.ElementTree as ET
from PIL import Image,ImageOps
from image_embed import ImagePlacement,embed_product_images
from xlsx_xml import NS_MAIN as M,NS_REL_DOC as R,NS_REL_PKG as P,NS_CT as C

def node(parent,tag,**attrs):return ET.SubElement(parent,'{'+M+'}'+tag,{k:str(v) for k,v in attrs.items()})
def xml(root):return ET.tostring(root,encoding='utf-8',xml_declaration=True)
def gray(raw):
    with Image.open(BytesIO(raw)) as im:
        im=ImageOps.exif_transpose(im).convert('RGBA')
        bg=Image.new('RGBA',im.size,'white');bg.alpha_composite(im)
        im=bg.convert('L');im.thumbnail((1200,1200))
        out=BytesIO();im.save(out,'PNG');return out.getvalue()

def styles():
    root=ET.Element('{'+M+'}styleSheet');fonts=node(root,'fonts',count=3)
    for size,bold in [(10,False),(10,True),(16,True)]:
        f=node(fonts,'font');node(f,'sz',val=size);node(f,'color',rgb='FF000000');node(f,'name',val='宋体')
        if bold:node(f,'b')
    fills=node(root,'fills',count=2)
    node(node(fills,'fill'),'patternFill',patternType='none');node(node(fills,'fill'),'patternFill',patternType='gray125')
    borders=node(root,'borders',count=2);b=node(borders,'border')
    for side in ('left','right','top','bottom'):node(node(b,side,style='thin'),'color',rgb='FF000000')
    node(b,'diagonal');node(node(root,'cellStyleXfs',count=1),'xf',numFmtId=0,fontId=0,fillId=0,borderId=0)
    b=node(borders,'border')
    for side in ('left','right'):node(node(b,side,style='thin'),'color',rgb='FF000000')
    node(b,'top');node(b,'bottom');node(b,'diagonal')
    xfs=node(root,'cellXfs',count=5)
    for font,horizontal,fmt in [(0,'center',0),(1,'center',0),(2,'center',0),(0,'left',0)]:
        xf=node(xfs,'xf',numFmtId=fmt,fontId=font,fillId=0,borderId=0,xfId=0,applyAlignment=1)
        node(xf,'alignment',horizontal=horizontal,vertical='center',wrapText=1)
    xf=node(xfs,'xf',numFmtId=0,fontId=0,fillId=0,borderId=1,xfId=0,applyAlignment=1)
    node(xf,'alignment',horizontal='center',vertical='center',wrapText=1)
    node(node(root,'cellStyles',count=1),'cellStyle',name='Normal',xfId=0,builtinId=0)
    return xml(root)

def write_batch(path,orders,session,order_date,expected_date,product_images,material_images,checkpoint):
    roots=[];placements=[];warnings=[];stats=dict(product=0,product_missing=0,material=0,material_missing=0)
    workbook=ET.Element('{'+M+'}workbook');sheets=node(workbook,'sheets');names=node(workbook,'definedNames')
    rels=ET.Element('{'+P+'}Relationships');ct=ET.Element('{'+C+'}Types')
    def rel(i,kind,target):ET.SubElement(rels,'{'+P+'}Relationship',Id='rId'+str(i),Type=R+'/'+kind,Target=target)
    def content(part,kind):ET.SubElement(ct,'{'+C+'}Override',PartName='/'+part,ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.'+kind+'+xml')
    ET.SubElement(ct,'{'+C+'}Default',Extension='rels',ContentType='application/vnd.openxmlformats-package.relationships+xml')
    ET.SubElement(ct,'{'+C+'}Default',Extension='xml',ContentType='application/xml')
    content('xl/workbook.xml','sheet.main');content('xl/styles.xml','styles')
    for idx,order in enumerate(orders,1):
        checkpoint();name=order.order_no[:31];root=ET.Element('{'+M+'}worksheet')
        props=node(root,'sheetPr');node(props,'pageSetUpPr',fitToPage=1,autoPageBreaks=0)
        view=node(node(root,'sheetViews'),'sheetView',workbookViewId=0,showGridLines=0)
        node(root,'sheetFormatPr',defaultRowHeight=24)
        cols=node(root,'cols')
        for c,w in enumerate([10,12,12,18,11,11,11,12],1):node(cols,'col',min=c,max=c,width=w,customWidth=1)
        data=node(root,'sheetData');merges=[];images=[]
        def row(n,values,height=24,style=0):
            r=node(data,'row',r=n,ht=height,customHeight=1)
            for c in range(8):
                v=values[c] if c<len(values) else None;cell=node(r,'c',r=chr(65+c)+str(n),s=style)
                if v is None:continue
                if isinstance(v,(int,float)) and math.isfinite(v):node(cell,'v').text=str(v)
                else:cell.set('t','inlineStr');node(node(cell,'is'),'t').text=str(v)
        entry=next(e for e in session.entries if e.order.order_no==order.order_no)
        row(1,['生产单'+('——'+entry.factory if entry.factory else '')],54,2);merges.append('A1:H1')
        row(2,['生产单号',order.order_no,'下单日期',order_date or order.order_date,'预计完成日期',expected_date or order.expected_date,'备注','及时沟通'],22,1)
        row(3,['货号',order.sku,'BOM明细（单件）',None,None,None,None,None],22,1)
        merges+=['C3:F3','G2:G3','H2:H3']
        row(4,['颜色','数量','材料图片','材料名称','数量','单位(条/个)','总用量','材料来源'],22,1)
        count=len(order.lines);capacity=max(14,count);height=22 if capacity<=18 else 18;material_height=0
        def text_lines(value,width):
            return sum(max(1,math.ceil(sum(2 if unicodedata.east_asian_width(c) in 'WF' else 1 for c in part)/width)) for part in str(value or '').split('\n'))
        name_start=None
        for i in range(5,5+capacity):
            line=order.lines[i-5] if i-5<count else None
            row_height=max(height,11*max(text_lines(line.material_name,17),text_lines(line.material_source,11))+3) if line else height
            material_height+=row_height
            checkpoint();row(i,[order.color if i==5 else None,order.quantity if i==5 else None,None,line.material_name if line else None,line.quantity if line else None,line.unit_count if line else None,line.total_use if line else None,line.material_source if line else None],row_height)
            # Keep the reference's continuous material-picture column.
            data[-1][2].set('s','4')
            if line:
                if line.material_name:
                    if name_start is not None and i-1>name_start:merges.append(f'D{name_start}:D{i-1}')
                    name_start=i
                elif name_start is None:name_start=i
            elif name_start is not None:
                if i-1>name_start:merges.append(f'D{name_start}:D{i-1}')
                name_start=None
            if line and material_images:
                raw,reason=session.material_catalog.image(line.material_code) if session.material_catalog else (None,'未加载材料图片库')
                if raw:images.append(('material',ImagePlacement(gray(raw),3,0,f'材料_{line.material_code}',row_1based=i,col_span=1,padding=2)))
                else:
                    # Explicit missing-image marker in the otherwise empty cell.
                    cell=data[-1][2];cell.set('t','inlineStr');node(node(cell,'is'),'t').text='缺图'
                    stats['material_missing']+=1;warnings.append(f'{order.order_no} / {line.material_code}：{reason}')
        if name_start is not None and 4+capacity>name_start:merges.append(f'D{name_start}:D{4+capacity}')
        image_label=5+capacity;row(image_label,['图片'],18,1);merges.append(f'A{image_label}:H{image_label}')
        picture_height=max(110,min(240,686-(54+66+18+material_height)))
        picture_row=image_label+1;row(picture_row,[],picture_height);merges.append(f'A{picture_row}:H{picture_row}')
        if product_images:
            raw=session.catalog.first_image_bytes(order.sku) if session.catalog else None
            if raw:images.append(('product',ImagePlacement(gray(raw),1,image_label,f'产品_{order.sku}',row_1based=picture_row,col_span=4,padding=5)))
            else:stats['product_missing']+=1;warnings.append(f'{order.order_no}：缺产品图片')
        if count>24 or material_height>650:warnings.append(f'{order.order_no} 材料 {count} 行，已完整排在一张 A4；打印会缩小，请检查文字可读性。')
        merge=node(root,'mergeCells',count=len(merges))
        for ref in merges:node(merge,'mergeCell',ref=ref)
        node(root,'printOptions',horizontalCentered=1)
        # Millimetres converted to inches, no dependency on printer defaults.
        node(root,'pageMargins',left=10/25.4,right=10/25.4,top=25/25.4,bottom=20/25.4,header=0,footer=0)
        node(root,'pageSetup',paperSize=9,orientation='portrait',fitToWidth=1,fitToHeight=1,blackAndWhite=1)
        node(sheets,'sheet',name=name,sheetId=idx,**{'{'+R+'}id':'rId'+str(idx)})
        node(names,'definedName',name='_xlnm.Print_Area',localSheetId=idx-1).text="'"+name.replace("'","''")+f"'!$A$1:$H${picture_row}"
        rel(idx,'worksheet',f'worksheets/sheet{idx}.xml');content(f'xl/worksheets/sheet{idx}.xml','worksheet')
        roots.append(root);placements.append((name,images))
    rel(len(orders)+1,'styles','styles.xml')
    package_rels=ET.Element('{'+P+'}Relationships')
    ET.SubElement(package_rels,'{'+P+'}Relationship',Id='rId1',Type=R+'/officeDocument',Target='xl/workbook.xml')
    with zipfile.ZipFile(path,'w',zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml',xml(ct));z.writestr('_rels/.rels',xml(package_rels));z.writestr('xl/workbook.xml',xml(workbook));z.writestr('xl/_rels/workbook.xml.rels',xml(rels));z.writestr('xl/styles.xml',styles())
        for idx,root in enumerate(roots,1):z.writestr(f'xl/worksheets/sheet{idx}.xml',xml(root))
    for name,images in placements:
        for kind in ('product','material'):
            found=[p for k,p in images if k==kind]
            if found:
                inserted=embed_product_images(path,name,found,checkpoint=checkpoint)
                if inserted!=len(found):raise ValueError('黑白生产单图片写入不完整。')
                stats[kind]+=inserted
    stats['warnings']=warnings
    return stats
