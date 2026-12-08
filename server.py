"""Local production workspace and Excel export service."""
from pathlib import Path
import sys, json, secrets, threading, time, uuid, os, mimetypes, logging
from datetime import datetime, timedelta, timezone
from dataclasses import asdict
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlsplit, parse_qs, quote
from io import BytesIO

BASE = Path(__file__).resolve().parent
from import_workflow import load_import
from bom_plan import load_bom_plan, bom_order_session
from converter import generate_files, ConversionError, GenerationCancelled
from workbook_source import FileStamp
from material_edit import MaterialSession
from order_numbers import reserve_bom_order_numbers
def load_edit_import(path):
    return MaterialSession.wrap(load_import(path))


class App:
    def __init__(self, storage=None):
        self.storage = Path(storage or BASE / 'runtime')
        self.output = self.storage / 'outputs'
        self.output.mkdir(parents=True, exist_ok=True)
        self.lock = threading.RLock()
        self.token = secrets.token_urlsafe(32)
        self.session = self.bom = None
        self.source = ''
        self.snapshot = ''
        self.revision = 0
        self.errors = {}
        self.job = None
        self.cancel = threading.Event()
        self.history = []
        self.settings = dict(template=str(BASE / 'assets/生产部生产单模板.xlsx'), product_images=True,
                             material_images=True, summary=True)
        try:
            saved = json.loads((self.storage / 'settings.json').read_text('utf-8'))
            self.settings.update({k:v for k,v in saved.items() if k in self.settings})
        except (OSError, ValueError): pass
        try: self.history = json.loads((self.storage / 'history.json').read_text('utf-8'))
        except (OSError, ValueError): pass

    def persist(self, name, value):
        target = self.storage / (name + '.json')
        temp = target.with_suffix('.tmp')
        temp.write_text(json.dumps(value, ensure_ascii=False, indent=2), 'utf-8')
        os.replace(temp, target)

    def guard(self, body, snapshot=True):
        if self.job and self.job['status']=='running': raise ConversionError('正在处理任务，请等待完成或取消。')
        if snapshot and (not self.snapshot or body.get('snapshot')!=self.snapshot or body.get('revision')!=self.revision):
            raise ConversionError('页面数据已过期，请刷新后重新操作。')

    def order(self, e):
        o=e.order
        info=self.session.catalog.get(o.sku) if self.session.catalog else None
        return dict(id=o.order_no, sku=o.sku, qty=o.quantity, color=o.color, material=len(e.material_rows),
                    status=self.session.level(e), local=self.session.is_locally_corrected(e), party=e.factory,
                    production_status=e.status, excluded=len(e.excluded_rows), date=o.order_date, due=o.expected_date,
                    has_image=bool(info and info.has_image and not info.needs_choice))

    def state(self):
        with self.lock:
            return dict(token=self.token, source=self.source, snapshot=self.snapshot, revision=self.revision,
                        orders=[self.order(e) for e in self.session.entries] if self.session else [],
                        global_issues=[i.line() for i in self.session.issues if not i.fatal] if self.session else [],
                        order_blockers=[asdict(i) for i in self.session.issues if i.fatal] if self.session else [],
                        bom_styles=[dict(sku=s.sku, name=(self.bom.catalog.get(s.sku).product_name if self.bom.catalog and self.bom.catalog.get(s.sku) else ''),
                                         status=s.level, material=len(s.rows), excluded=s.excluded,
                                         problems=s.problems, reviews=s.reviews) for s in self.bom.styles.values()] if self.bom else [],
                        bom_global=self.bom.global_problems if self.bom else [],
                        available=dict(orders=self.session is not None, bom=self.bom is not None),
                        errors=self.errors, job=self.job, history=self.history, settings=self.settings,
                        output=str(self.output), version='V1.0')

    def detail(self, no):
        with self.lock:
            if not self.session: raise ConversionError('请先导入生产订单数据。')
            e=next((e for e in self.session.entries if e.order.order_no==no),None)
            if e is None: raise ConversionError('生产单不存在。')
            original={r['_row']:r for r in self.session.source_tables.get('生产订单用料表',[]) if str(r.get('生产单号','')).strip()==no}
            rows=[]
            for r in self.session.effective_rows(no,True):
                n=r['_row'];key=(no,n)
                rows.append(dict(row=n, name=r.get('材料别名') or r.get('BOM明细'), code=r.get('物料编号'),
                                 unit=r.get('单位'), original=original.get(n,{}).get('单件用量'),
                                 usage=self.session.corrections.get((no,n),r.get('单件用量')),
                                 corrected=(no,n) in self.session.corrections, excluded=n in e.excluded_rows,
                                 added=n<0,replaced=n>=0 and key in self.session.material_overrides,removed=key in self.session.removed,
                                 original_name=original.get(n,{}).get('材料别名')))
            info=self.session.catalog.get(e.order.sku) if self.session.catalog else None
            return dict(**self.order(e), rows=rows, issues=[i.line() for i in self.session.issues_for(e)],
                        material_history=[x for x in self.session.material_history if x['order_no']==no],
                        row_counts=dict(original=len(original),added=sum(r['added'] for r in rows),removed=sum(r['removed'] for r in rows),active=len(e.material_rows)),
                        history=[x for x in self.session.correction_history if x['order_no']==no],
                        quantity_corrected=no in self.session.quantity_corrections,
                        product=dict(needs_choice=info.needs_choice, selected=info.selected_row,
                                     records=[dict(row=r.row,name=r.product_name,parent=r.parent,images=len(r.image_members)) for r in info.records]) if info else None)

    def bom_detail(self, sku):
        with self.lock:
            if not self.bom or sku not in self.bom.styles: raise ConversionError('当前 BOM 中没有此货号。')
            style=self.bom.styles[sku]
            info=self.bom.catalog.get(sku) if self.bom.catalog else None
            return dict(sku=sku,has_image=bool(info and info.has_image and not info.needs_choice),
                        rows=[dict(name=r.get('材料别名'),code=r.get('物料编号'),unit=r.get('单位'),usage=r.get('单件用量'),
                                   origin=r.get('_origin')) for r in style.rows])

    def launch(self, kind, fn):
        self.cancel=threading.Event()
        job=dict(id=uuid.uuid4().hex,kind=kind,status='running',done=0,total=1,message='正在处理',error='')
        self.job=job
        def progress(d,t,m):
            with self.lock: job.update(done=d,total=t,message=m)
        def run():
            try:
                fn(progress)
                with self.lock: job.update(status='done',message='处理完成',done=job['total'])
            except GenerationCancelled as exc:
                with self.lock: job.update(status='cancelled',message=str(exc))
            except Exception as exc:
                logging.exception('Job failed')
                with self.lock: job.update(status='failed',error=str(exc),message='处理失败，请查看详情')
        threading.Thread(target=run,daemon=True).start()
        return {'job':job['id']}

    def import_source(self, body):
        path=Path(str(body.get('path','')).strip().strip('"')).resolve()
        if not path.is_file() or path.suffix.lower() not in ('.zip','.xlsx'): raise ConversionError('请选择存在的 ZIP 或 XLSX 文件。')
        def run(progress):
            results={}; errors={}
            stamp=FileStamp.capture(path)
            for i,(mode,loader) in enumerate((('orders',load_edit_import),('bom',load_bom_plan))):
                if self.cancel.is_set(): raise GenerationCancelled('导入已取消，保留之前的数据。')
                progress(i,2,'正在读取'+('生产订单' if mode=='orders' else 'BOM 单'))
                try: results[mode]=loader(path)
                except Exception as exc: errors[mode]=str(exc)
            stamp.check()
            if self.cancel.is_set(): raise GenerationCancelled('导入已取消，保留之前的数据。')
            if not results: raise ConversionError('\n'.join(errors.values()))
            with self.lock:
                self.session=results.get('orders');self.bom=results.get('bom');self.errors=errors
                self.source=str(path);self.snapshot=uuid.uuid4().hex;self.revision=0
        return self.launch('导入数据',run)

    def generate(self, body):
        is_bom=body.get('mode')=='bom'
        review=body.get('review') is True
        if is_bom:
            if not self.bom: raise ConversionError('当前文件没有可用 BOM 数据。')
            qty=body.get('quantities',{})
            if not isinstance(qty,dict): raise ConversionError('计划数量格式错误。')
            bom_entries = self.bom.entries(qty, review)
        else:
            if not self.session: raise ConversionError('请先导入订单。')
            selected=body.get('selected',[])
            if not isinstance(selected,list): raise ConversionError('订单选择格式错误。')
            self.session.select_orders(selected,review)
        settings=dict(self.settings)
        template_stamp=FileStamp.capture(settings['template'])
        source=self.source; snapshot=self.snapshot; revision=self.revision
        folder=self.output/(datetime.now().strftime('%Y%m%d_%H%M%S')+'_'+uuid.uuid4().hex[:6])
        def run(progress):
            order_numbers = {}
            if is_bom:
                self.bom.check()
                template_stamp.check()
                if self.cancel.is_set():
                    raise GenerationCancelled('已取消生成。')
                day = datetime.now(timezone(timedelta(hours=8))).date()
                order_numbers = reserve_bom_order_numbers(
                    self.storage / 'order_numbers.sqlite3', day, list(qty),
                )
                session = bom_order_session(self.bom, bom_entries, order_numbers, day)
                order_selection = list(order_numbers.values())
            else:
                session = self.session
                order_selection = selected
            result = generate_files(
                session.source, settings['template'], folder, order_selection,
                order_date='' if is_bom else body.get('order_date', ''),
                expected_date='' if is_bom else body.get('expected_date', ''),
                session=session, allow_review=review, include_product_images=settings['product_images'],
                include_material_images=settings['material_images'], include_summary=is_bom or settings['summary'],
                expected_template_stamp=template_stamp, cancel_event=self.cancel, progress_callback=progress,
            )
            files=list(result.files)
            if result.correction_file and result.correction_file not in files: files.append(result.correction_file)
            stats={k:v for k,v in asdict(result).items() if k not in ('files','summary_file','correction_file','warnings')}
            record=dict(id=uuid.uuid4().hex, type='BOM 生产单与备料单' if is_bom else '生产订单',
                        time=datetime.now().isoformat(timespec='seconds'),source=source,snapshot=snapshot,revision=revision,
                        count=result.selected_count,stats=stats,warnings=result.warnings,folder=str(folder),
                        order_numbers=list(order_numbers.values()),
                        files=[dict(name=p.name,path=str(p)) for p in files])
            with self.lock:
                self.history.insert(0,record)
                try: self.persist('history',self.history)
                except OSError: record['warnings'].append('文件已生成，但输出记录保存失败，请到输出目录查看。')
        return self.launch('生成 BOM 生产单与备料单' if is_bom else '生成生产订单',run)

    def file(self, run_id, index):
        record=next((h for h in self.history if h['id']==run_id),None)
        if record is None: raise ConversionError('输出记录不存在。')
        p=Path(record['files'][int(index)]['path']).resolve()
        if not p.is_relative_to(self.output.resolve()) or not p.is_file(): raise ConversionError('文件已移动或不可用。')
        return p

    def post(self, route, body):
        with self.lock:
            if route=='cancel':
                if self.job and self.job['status']=='running': self.cancel.set()
                return {'ok':True}
            self.guard(body,snapshot=route not in ('import','settings','open','pick'))
            if route=='import': return self.import_source(body)
            if route=='generate': return self.generate(body)
            if route=='material':
                if not self.session:raise ConversionError('请先导入订单。')
                self.session.edit_material(body['order'],body['operation'],row=body.get('row'),code=body.get('code',''),
                    usage=body.get('usage'),reason=body.get('reason',''),confirmed=body.get('confirmed') is True,
                    duplicate_confirmed=body.get('duplicate_confirmed') is True)
                self.revision+=1
                return {'ok':True}
            if route=='correct':
                if not self.session: raise ConversionError('请先导入生产订单。')
                args=dict(confirmed=body.get('confirmed') is True,undo=body.get('undo') is True)
                if body.get('field')=='quantity': self.session.correct_quantity(body['order'],body.get('value'),**args)
                elif body.get('field')=='usage': self.session.correct_usage(body['order'],int(body['row']),body.get('value'),**args)
                else: raise ConversionError('不支持的修正字段。')
                self.revision+=1
                return {'ok':True}
            if route=='choose':
                if body.get('confirmed') is not True: raise ConversionError('请确认款式记录。')
                if not self.session or not self.session.catalog: raise ConversionError('没有款式资料。')
                self.session.assert_unchanged()
                self.session.catalog.choose_record(body['sku'],int(body['row']))
                self.revision+=1
                return {'ok':True}
            if route=='settings':
                values=body.get('settings',{})
                template=Path(str(values.get('template',self.settings['template']))).resolve()
                if not template.is_file() or template.suffix.lower()!='.xlsx': raise ConversionError('模板必须是存在的 XLSX 文件。')
                from converter import detect_template_slots
                if len(detect_template_slots(template))<2: raise ConversionError('模板至少需要两个有效生产单区域。')
                updated=dict(self.settings,template=str(template))
                for k in ('product_images','material_images','summary'):
                    if k in values:
                        if not isinstance(values[k],bool): raise ConversionError('开关值无效。')
                        updated[k]=values[k]
                self.persist('settings',updated)
                self.settings=updated
                return {'ok':True}
            if route=='open':
                p=self.file(body['id'],body['index']) if body.get('id') else self.output
                os.startfile(p)
                return {'ok':True}
            if route=='pick':
                # Own short-lived picker process keeps Tk off HTTP threads.
                import subprocess
                result=subprocess.run([sys.executable,str(BASE/'pick_file.py'),body.get('kind','source')],
                                      capture_output=True,encoding='utf-8',timeout=180)
                if result.returncode: raise ConversionError('文件选择器未能打开，请直接填写完整路径。')
                return {'path':result.stdout.strip()}
            raise ConversionError('未知操作。')


class Handler(BaseHTTPRequestHandler):
    server_version='ProductionLocal/1.0'
    def log_message(self,fmt,*args): logging.info(fmt,*args)
    @property
    def app(self): return self.server.app
    def trusted(self):
        authority=f'127.0.0.1:{self.server.server_port}'
        return self.headers.get('Host')==authority and self.headers.get('Origin',f'http://{authority}')==f'http://{authority}'
    def send(self,code,data,mime='application/json; charset=utf-8',extra=None):
        if isinstance(data,(dict,list)): data=json.dumps(data,ensure_ascii=False,allow_nan=False).encode('utf-8')
        if isinstance(data,str): data=data.encode('utf-8')
        self.send_response(code);self.send_header('Content-Type',mime);self.send_header('Content-Length',str(len(data)))
        self.send_header('Cache-Control','no-store');self.send_header('X-Content-Type-Options','nosniff')
        self.send_header('X-Frame-Options','DENY')
        self.send_header('Content-Security-Policy',"default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; connect-src 'self'; frame-ancestors 'none'")
        for k,v in (extra or {}).items(): self.send_header(k,v)
        self.end_headers();self.wfile.write(data)
    def do_GET(self):
        if not self.trusted(): return self.send(403,{'error':'仅允许本机同源访问。'})
        url=urlsplit(self.path);q=parse_qs(url.query)
        try:
            if url.path=='/api/state': return self.send(200,self.app.state())
            if url.path=='/api/detail': return self.send(200,self.app.detail(q.get('order',[''])[0]))
            if url.path=='/api/materials':
                with self.app.lock:return self.send(200,self.app.session.material_choices() if self.app.session else [])
            if url.path=='/api/bom-detail': return self.send(200,self.app.bom_detail(q.get('sku',[''])[0]))
            if url.path=='/api/file':
                p=self.app.file(q['id'][0],q['index'][0])
                return self.send(200,p.read_bytes(),mimetypes.guess_type(p.name)[0] or 'application/octet-stream',
                                 {'Content-Disposition':"attachment; filename*=UTF-8''"+quote(p.name)})
            if url.path=='/api/image':
                with self.app.lock:
                    if q.get('snapshot',[''])[0]!=self.app.snapshot: raise ConversionError('图片快照过期。')
                    mode=q.get('mode',['orders'])[0]
                    owner=self.app.bom if mode=='bom' else self.app.session
                    if not owner or not owner.catalog: return self.send(404,b'')
                    owner.check() if mode=='bom' else owner.assert_unchanged()
                    data=owner.catalog.first_image_bytes(q.get('sku',[''])[0])
                if not data:return self.send(404,b'')
                from PIL import Image,ImageOps
                with Image.open(BytesIO(data)) as im:
                    im=ImageOps.exif_transpose(im);im.thumbnail((360,360));buf=BytesIO();im.convert('RGB').save(buf,format='JPEG')
                return self.send(200,buf.getvalue(),'image/jpeg')
            files={'/':'index.html','/index.html':'index.html','/app.js':'app.js','/styles.css':'styles.css','/web.css':'web.css'}
            if url.path not in files:return self.send(404,{'error':'不存在的页面'})
            p=BASE/'dist'/files[url.path]
            return self.send(200,p.read_bytes(),(mimetypes.guess_type(p.name)[0] or 'text/plain')+'; charset=utf-8')
        except (KeyError,ValueError,IndexError,ConversionError) as exc:self.send(400,{'error':str(exc)})
        except Exception as exc:logging.exception('Read failed');self.send(500,{'error':str(exc)})
    def do_POST(self):
        if not self.trusted() or not secrets.compare_digest(self.headers.get('X-Local-Token',''),self.app.token):
            return self.send(403,{'error':'请求校验失败，请从本机页面重新打开。'})
        try:
            n=int(self.headers.get('Content-Length','0'))
            if not 0<n<=1024*1024: raise ConversionError('请求体大小无效。')
            body=json.loads(self.rfile.read(n))
            if not isinstance(body,dict):raise ConversionError('请求格式无效。')
            route=urlsplit(self.path).path
            if not route.startswith('/api/'):return self.send(404,{'error':'未知接口'})
            self.send(200,self.app.post(route[5:],body))
        except (ValueError,KeyError,IndexError,ConversionError) as exc:self.send(400,{'error':str(exc)})
        except Exception as exc:logging.exception('Action failed');self.send(500,{'error':str(exc)})

def make_server(port=8110,storage=None):
    server=ThreadingHTTPServer(('127.0.0.1',port),Handler)
    server.app=App(storage)
    return server

if __name__=='__main__':
    import argparse,webbrowser
    parser=argparse.ArgumentParser();parser.add_argument('--port',type=int,default=8110);parser.add_argument('--open',action='store_true')
    args=parser.parse_args()
    logging.basicConfig(level=logging.INFO,format='%(asctime)s %(message)s')
    try: server=make_server(args.port)
    except OSError as exc:
        print(f'无法启动本机服务：{exc}。可用 --port 指定其他端口。', file=sys.stderr)
        sys.exit(1)
    url=f'http://127.0.0.1:{server.server_port}/'
    print('Local: '+url,flush=True)
    if args.open:webbrowser.open(url)
    try:server.serve_forever()
    except KeyboardInterrupt:pass
    finally:server.server_close()
