"""Order-local material overlays. Never modify source tables or BOM definitions."""
from copy import deepcopy
from datetime import datetime
from collections import defaultdict
import json, re
from import_workflow import ImportSession, inspect_tables, Issue, text, number
from converter import ConversionError


class MaterialSession(ImportSession):
    @classmethod
    def wrap(cls, session):
        session.__class__=cls
        session.material_overrides={}
        session.removed=set()
        session.material_history=[]
        session.next_local_row=-1
        session.original_entries=deepcopy(session.entries)
        return session

    def material_choices(self):
        groups=defaultdict(list)
        for r in self.source_tables.get('材料表',[]):
            if text(r.get('材料编号')):groups[text(r['材料编号'])].append(r)
        choices=[]
        for code,rs in groups.items():
            identities={(text(r.get('材料名称')),text(r.get('单位')).lower(),text(r.get('材料类别'))) for r in rs}
            name,unit,category=next(iter(identities))
            categories={p.strip() for p in re.split('[,，\n]',category) if p.strip()}
            reason='编号对应多个材料身份' if len(identities)!=1 else '不允许添加工费' if '工费' in categories else '缺少名称/类别或单位不受支持' if not name or len(name)>200 or not categories or unit not in ('m','个') else ''
            info=self.material_catalog.records.get(code) if self.material_catalog else None
            choices.append(dict(code=code,name=name,unit=unit,category=category,problem=reason,has_image=bool(info and info.members and not info.conflict)))
        return choices

    def effective_rows(self,no,include_removed=False):
        rows=super().usage_rows(no)
        ids={r['_row'] for r in rows}
        rows += [deepcopy(r) for (order,n),r in self.material_overrides.items() if order==no and n not in ids]
        result=[]
        for r in rows:
            key=(no,r['_row'])
            r=deepcopy(self.material_overrides.get(key,r))
            if key in self.corrections:r['单件用量']=self.corrections[key]
            if no in self.quantity_corrections:r['订单数量']=self.quantity_corrections[no]
            if include_removed or key not in self.removed:result.append(r)
        return result

    def usage_rows(self,no):
        # Existing quantity/use editing can address stable local row IDs as well.
        rows=super().usage_rows(no)
        ids={r['_row'] for r in rows}
        rows += [deepcopy(r) for (order,n),r in self.material_overrides.items() if order==no and n not in ids]
        return [deepcopy(self.material_overrides.get((no,r['_row']),r)) for r in rows]

    def correct_usage(self,no,row,value=None,**kwargs):
        if (no,row) in self.removed:raise ConversionError('已移除材料不能修改用量，请先恢复。')
        return super().correct_usage(no,row,value,**kwargs)

    def _recheck(self,changes,quantities):
        tables=deepcopy(self.source_tables)
        rows=tables['生产订单用料表']
        ids={(text(r.get('生产单号')),r['_row']) for r in rows}
        rows += [deepcopy(r) for k,r in self.material_overrides.items() if k not in ids]
        active=[]
        for raw in rows:
            no=text(raw.get('生产单号'));key=(no,raw['_row'])
            if key in self.removed:continue
            r=deepcopy(self.material_overrides.get(key,raw))
            if key in changes:r['单件用量']=changes[key]
            if no in quantities:r['订单数量']=quantities[no]
            active.append(r)
        tables['生产订单用料表']=active
        for r in tables.get('生产进度表',[]):
            if text(r.get('生产单号')) in quantities:r['生产数量']=quantities[text(r['生产单号'])]
        checked=inspect_tables(self.source,self.stamps,tables,self.catalog,self.workbook_name)
        seen={e.order.order_no for e in checked.entries}
        for original in self.original_entries:
            if original.order.order_no not in seen:
                e=deepcopy(original);e.material_rows=[];e.order.lines=[];e.excluded_rows=[]
                e.issues=[Issue('不能生成',e.order.order_no,'本地材料编辑','材料','全部材料已移除，没有可输出的实体材料。')]
                checked.entries.append(e)
        return checked

    def is_locally_corrected(self,entry):
        no=entry.order.order_no
        return super().is_locally_corrected(entry) or any(k[0]==no for k in self.material_overrides) or any(k[0]==no for k in self.removed)

    def edit_material(self,no,operation,*,row=None,code='',usage=None,reason='',confirmed=False,duplicate_confirmed=False):
        self.assert_unchanged()
        if not confirmed or not text(reason):raise ConversionError('请确认源系统已完成相同修正，并填写原因。')
        if len(reason)>500:raise ConversionError('原因请控制在 500 字以内。')
        original=next((e for e in self.original_entries if e.order.order_no==no),None)
        if not original:raise ConversionError('生产单不存在。')
        current={r['_row']:r for r in self.effective_rows(no,True)}
        if operation!='add' and row not in current:raise ConversionError('材料行不存在，请刷新。')
        if operation not in ('add','replace','remove','restore','reset'):raise ConversionError('未知材料操作。')
        if operation in ('replace','remove') and (no,row) in self.removed:raise ConversionError('材料已经移除，请先恢复。')
        if operation=='restore' and (no,row) not in self.removed:raise ConversionError('此行未被移除。')
        if operation=='reset' and ((no,row) not in self.material_overrides or row<0):raise ConversionError('此行没有可撤销的原材料替换。')
        before=deepcopy(current.get(row))
        overrides=deepcopy(self.material_overrides);removed=set(self.removed);corrections=dict(self.corrections)
        saved=(self.material_overrides,self.removed,self.corrections)
        if operation in ('add','replace'):
            choice=next((m for m in self.material_choices() if m['code']==code),None)
            if not choice or choice['problem']:raise ConversionError(choice['problem'] if choice else '材料表中无此编号。')
            if isinstance(usage,bool) or number(usage) is None or number(usage)<0:raise ConversionError('单件用量必须为非负有限数字；零用量仍需复核。')
            duplicates=[r for r in self.effective_rows(no) if text(r.get('物料编号'))==code and (operation=='add' or r['_row']!=row)]
            if duplicates and not duplicate_confirmed:raise ConversionError('本单已有相同材料，请确认需要独立重复添加，不会在编辑列表自动合并。')
            if operation=='add':row=self.next_local_row
            base=deepcopy(before or super().usage_rows(no)[0])
            base.update({'生产单号':no,'货号':original.order.sku,'订单数量':self.quantity_corrections.get(no,original.order.quantity),
                         '物料编号':code,'材料别名':choice['name'],'单位':choice['unit'],'材料类别':choice['category'],
                         '单件用量':text(usage),'BOM明细':'','_row':row,'_sheet':'生产订单用料表',
                         '_origin':f'本地材料编辑 / {no} / '+('新增 '+str(-row) if row<0 else '源行 '+str(row))})
            base.pop('_identity',None)
            overrides[(no,row)]=base;corrections.pop((no,row),None)
        elif operation=='remove':removed.add((no,row))
        elif operation=='restore':removed.remove((no,row))
        elif operation=='reset':overrides.pop((no,row));corrections.pop((no,row),None)
        self.material_overrides,self.removed,self.corrections=overrides,removed,corrections
        try:checked=self._recheck(corrections,self.quantity_corrections)
        except Exception:
            self.material_overrides,self.removed,self.corrections=saved
            raise
        self.entries,self.issues=checked.entries,checked.issues
        if operation=='add':self.next_local_row-=1
        after=next((r for r in self.effective_rows(no,True) if r['_row']==row),None)
        self.material_history.append(dict(time=datetime.now().astimezone().isoformat(timespec='seconds'),order_no=no,row=row,
            action=operation,reason=reason,before=before,after=after,removed=(no,row) in self.removed,
            confirmation='用户声明源系统已完成相同修正，软件未自动核实'))

    def correction_text(self,selected=None):
        old=super().correction_text(selected)
        events=[x for x in self.material_history if selected is None or x['order_no'] in selected]
        if not events:return old
        return old+'\n\n本单材料变更记录（原文件与 BOM 未修改）\n'+json.dumps(events,ensure_ascii=False,indent=2,default=str)
