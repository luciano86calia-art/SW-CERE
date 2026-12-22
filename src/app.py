import sys, os, json, re, uuid, shutil, tempfile, time
from pathlib import Path
from datetime import datetime

from PySide6.QtCore import Qt, QTimer, QSize
from PySide6.QtGui import QPixmap, QImage, QFont, QAction
from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QLabel, QLineEdit, QPushButton,
    QVBoxLayout, QHBoxLayout, QGridLayout, QFormLayout, QMessageBox, QDialog, QTabWidget,
    QComboBox, QCheckBox, QSpinBox, QFileDialog, QListWidget, QListWidgetItem, QInputDialog,
    QGroupBox, QScrollArea, QDoubleSpinBox)

try:
    import cv2
except Exception:
    cv2 = None

APP_NAME = 'Storico Alberi in Cera'
RESOURCE_DIR = Path(getattr(sys, '_MEIPASS', Path(__file__).resolve().parent.parent))
DEFAULT_LOGO = RESOURCE_DIR / 'assets' / 'silver_spa_logo.png'
APP_DIR = Path(os.environ.get('APPDATA', str(Path.home()))) / 'Mattioli' / 'StoricoAlberiCera'
APP_DIR.mkdir(parents=True, exist_ok=True)
CONFIG_FILE = APP_DIR / 'config.json'

DEFAULT_CONFIG = {
    'company_logo': str(DEFAULT_LOGO), 'show_title': False, 'title': '',
    'footer': '© 2026 Tutti i diritti riservati',
    'fields': [
        {'key':'nr_fusione','label':'NR. FUSIONE','type':'text','required':True,'enabled':True},
        {'key':'nr_cilindro','label':'NR. CILINDRO','type':'text','required':True,'enabled':True},
        {'key':'peso_cera','label':'PESO CERA (g)','type':'number','required':True,'enabled':True}],
    'users':['OP01'], 'photo_path':str(Path.home()/'OneDrive'/'Storico_Alberi_Cera'/'Foto'),
    'excel_path':'Storico_Alberi_Cera.xlsx', 'camera_index':0,
    'printer':'', 'label_width_mm':57, 'label_height_mm':32, 'font_size':20,
    'bold':True, 'align':'center', 'print_fields':['nr_fusione','nr_cilindro','peso_cera'],
    'print_qr':False, 'qr_payload':'record_id',
    'graph_client_id':'', 'graph_tenant':'organizations', 'graph_drive_path':'Storico_Alberi_Cera/Storico_Alberi_Cera.xlsx',
    'graph_table':'Storico', 'graph_enabled':False
}

def load_config():
    if CONFIG_FILE.exists():
        try:
            data=json.loads(CONFIG_FILE.read_text(encoding='utf-8'))
            merged=DEFAULT_CONFIG.copy(); merged.update(data); return merged
        except Exception: pass
    save_config(DEFAULT_CONFIG); return DEFAULT_CONFIG.copy()

def save_config(c):
    tmp=CONFIG_FILE.with_suffix('.tmp'); tmp.write_text(json.dumps(c,ensure_ascii=False,indent=2),encoding='utf-8'); tmp.replace(CONFIG_FILE)

def safe_name(s):
    return re.sub(r'[^A-Za-z0-9._-]+','_',str(s)).strip('._') or 'dato'

class GraphExcel:
    """Append-only Microsoft Graph Excel table writer. Requires tenant-approved public client app registration."""
    def __init__(self, cfg): self.cfg=cfg; self.token=None
    def _login(self):
        import msal, requests
        cache=msal.SerializableTokenCache()
        cache_file=APP_DIR/'msal_cache.json'
        if cache_file.exists():
            try: cache.deserialize(cache_file.read_text(encoding='utf-8'))
            except Exception: pass
        app=msal.PublicClientApplication(self.cfg['graph_client_id'], authority=f"https://login.microsoftonline.com/{self.cfg['graph_tenant']}", token_cache=cache)
        accounts=app.get_accounts()
        result=app.acquire_token_silent(['Files.ReadWrite','User.Read'], account=accounts[0]) if accounts else None
        if not result:
            flow=app.initiate_device_flow(scopes=['Files.ReadWrite','User.Read'])
            if 'user_code' not in flow: raise RuntimeError('Impossibile avviare l’accesso Microsoft: '+str(flow))
            QMessageBox.information(None,'Accesso Microsoft',flow['message'])
            result=app.acquire_token_by_device_flow(flow)
        if 'access_token' not in result: raise RuntimeError(result.get('error_description','Autenticazione Microsoft non riuscita'))
        self.token=result['access_token']
        if cache.has_state_changed: cache_file.write_text(cache.serialize(),encoding='utf-8')
        return requests
    def count_today(self):
        import requests
        if not self.token: requests=self._login()
        else: requests=__import__('requests')
        headers={'Authorization':'Bearer '+self.token}
        p=self.cfg['graph_drive_path'].replace("'","''")
        table=self.cfg.get('graph_table','Storico').replace("'","''")
        url=f"https://graph.microsoft.com/v1.0/me/drive/root:/{p}:/workbook/tables('{table}')/rows?$top=5000"
        total=0; today=datetime.now().strftime('%Y-%m-%d')
        while url:
            r=requests.get(url,headers=headers,timeout=45); r.raise_for_status(); payload=r.json()
            for item in payload.get('value',[]):
                vals=item.get('values',[])
                if vals and vals[0] and len(vals[0])>1 and str(vals[0][1])[:10]==today: total+=1
            url=payload.get('@odata.nextLink')
        return total
    def append(self, values):
        import requests, time
        if not self.token: requests=self._login()
        else: requests=__import__('requests')
        headers={'Authorization':'Bearer '+self.token,'Content-Type':'application/json'}
        p=self.cfg['graph_drive_path'].replace("'","''")
        base=f"https://graph.microsoft.com/v1.0/me/drive/root:/{p}:"
        table=self.cfg.get('graph_table','Storico').replace("'","''")
        url=f"{base}/workbook/tables('{table}')/rows/add"
        last=None
        for attempt in range(4):
            r=requests.post(url,headers=headers,json={'values':[values]},timeout=45)
            if r.status_code < 300: return True
            last=f"Microsoft Graph ({r.status_code}): {r.text[:700]}"
            if r.status_code not in (423,429,500,502,503,504): break
            time.sleep(1.5*(attempt+1))
        raise RuntimeError(last or 'Errore durante la scrittura su OneDrive')

class LoginDialog(QDialog):
    def __init__(self,cfg):
        super().__init__(); self.cfg=cfg; self.user_code=''; self.setWindowTitle('Accesso utente'); self.setFixedWidth(390)
        self.setStyleSheet(STYLE)
        l=QVBoxLayout(self); logo=QLabel(); logo.setAlignment(Qt.AlignCenter)
        if Path(self.cfg.get('company_logo','')).exists(): logo.setPixmap(QPixmap(self.cfg['company_logo']).scaledToHeight(58,Qt.SmoothTransformation))
        else: logo.setText('SILVER SPA'); logo.setObjectName('brand')
        l.addWidget(logo)
        l.addWidget(QLabel('Inserisci il tuo codice utente:'))
        self.code=QLineEdit(); self.code.setPlaceholderText('COD. UTENTE'); self.code.setMaxLength(40); l.addWidget(self.code)
        b=QPushButton('ACCEDI'); b.setObjectName('primary'); b.clicked.connect(self.accept_user); l.addWidget(b)
        self.code.returnPressed.connect(self.accept_user)
    def accept_user(self):
        v=self.code.text().strip()
        if v not in self.cfg['users']:
            QMessageBox.warning(self,'Accesso negato','Codice utente non riconosciuto o disabilitato.'); return
        self.user_code=v; self.accept()

class SettingsDialog(QDialog):
    def __init__(self,cfg):
        super().__init__(); self.cfg=json.loads(json.dumps(cfg)); self.setWindowTitle('Impostazioni amministratore'); self.resize(850,650); self.setStyleSheet(STYLE)
        root=QVBoxLayout(self); tabs=QTabWidget(); root.addWidget(tabs)
        # Generali
        w=QWidget(); f=QFormLayout(w)
        self.title_on=QCheckBox('Visualizza titolo accanto al logo'); self.title_on.setChecked(self.cfg['show_title']); f.addRow(self.title_on)
        self.title=QLineEdit(self.cfg['title']); f.addRow('Titolo personalizzato',self.title)
        self.footer=QLineEdit(self.cfg['footer']); f.addRow('Footer / copyright',self.footer)
        self.logo=QLineEdit(self.cfg['company_logo']); lb=QPushButton('Sfoglia…'); lb.clicked.connect(lambda:self.pick(self.logo,'Immagine logo (*.png *.jpg *.jpeg *.bmp)'))
        row=QHBoxLayout(); row.addWidget(self.logo); row.addWidget(lb); f.addRow('Logo aziendale',row)
        tabs.addTab(w,'Generali')
        # Campi
        w=QWidget(); v=QVBoxLayout(w); self.fields=QListWidget(); v.addWidget(self.fields)
        for x in self.cfg['fields']: QListWidgetItem(f"{x['label']}  |  {x['type']}  |  {'Obbligatorio' if x['required'] else 'Facoltativo'}",self.fields)
        hb=QHBoxLayout(); add=QPushButton('Aggiungi'); edit=QPushButton('Modifica'); rem=QPushButton('Rimuovi')
        add.clicked.connect(self.add_field); edit.clicked.connect(self.edit_field); rem.clicked.connect(self.remove_field)
        for b in (add,edit,rem): hb.addWidget(b)
        v.addLayout(hb); tabs.addTab(w,'Campi')
        # Paths
        w=QWidget(); f=QFormLayout(w)
        self.photo=QLineEdit(self.cfg['photo_path']); b=QPushButton('Sfoglia…'); b.clicked.connect(lambda:self.pick(self.photo,'Cartella destinazione',True)); rr=QHBoxLayout(); rr.addWidget(self.photo); rr.addWidget(b); f.addRow('Cartella fotografie',rr)
        self.xlsx=QLineEdit(self.cfg['excel_path']); f.addRow('Percorso Excel locale (fallback)',self.xlsx)
        self.cam=QSpinBox(); self.cam.setRange(0,20); self.cam.setValue(int(self.cfg['camera_index'])); f.addRow('Indice fotocamera',self.cam)
        tabs.addTab(w,'Percorsi e fotocamera')
        # Users
        w=QWidget(); v=QVBoxLayout(w); self.users=QListWidget(); self.users.addItems(self.cfg['users']); v.addWidget(self.users)
        hb=QHBoxLayout(); a=QPushButton('Aggiungi utente'); d=QPushButton('Rimuovi utente'); a.clicked.connect(self.add_user); d.clicked.connect(self.remove_user); hb.addWidget(a); hb.addWidget(d); v.addLayout(hb); tabs.addTab(w,'Utenti')
        # Print
        w=QWidget(); f=QFormLayout(w); self.print_form=f; self.printchecks={}
        for fld in self.cfg['fields']:
            cb=QCheckBox(fld['label']); cb.setChecked(fld['key'] in self.cfg['print_fields']); self.printchecks[fld['key']]=cb; f.addRow(cb)
        self.qr=QCheckBox('Aggiungi QR Code'); self.qr.setChecked(self.cfg['print_qr']); f.addRow(self.qr)
        self.qr_payload=QComboBox(); self.qr_payload.addItems(['record_id','dati registrazione','NR. FUSIONE + NR. CILINDRO']); self.qr_payload.setCurrentText(self.cfg['qr_payload']); f.addRow('Contenuto QR',self.qr_payload)
        self.font=QSpinBox(); self.font.setRange(6,48); self.font.setValue(self.cfg['font_size']); f.addRow('Dimensione carattere (pt)',self.font)
        self.bold=QCheckBox('Grassetto'); self.bold.setChecked(self.cfg['bold']); f.addRow(self.bold)
        self.printer=QLineEdit(self.cfg['printer']); f.addRow('Stampante DYMO (nome Windows)',self.printer)
        self.lw=QSpinBox(); self.lw.setRange(20,100); self.lw.setValue(self.cfg['label_width_mm']); f.addRow('Larghezza etichetta (mm)',self.lw)
        self.lh=QSpinBox(); self.lh.setRange(10,150); self.lh.setValue(self.cfg['label_height_mm']); f.addRow('Altezza etichetta (mm)',self.lh)
        tabs.addTab(w,'Stampa DYMO')
        # Graph
        w=QWidget(); f=QFormLayout(w); self.gon=QCheckBox('Usa Microsoft Graph per Excel su OneDrive'); self.gon.setChecked(self.cfg['graph_enabled']); f.addRow(self.gon)
        self.client=QLineEdit(self.cfg['graph_client_id']); f.addRow('Microsoft Entra App (Client ID)',self.client)
        self.tenant=QLineEdit(self.cfg['graph_tenant']); f.addRow('Tenant (organizations o ID)',self.tenant)
        self.drivepath=QLineEdit(self.cfg['graph_drive_path']); f.addRow('Percorso workbook in OneDrive',self.drivepath)
        self.table=QLineEdit(self.cfg['graph_table']); f.addRow('Nome tabella Excel',self.table)
        note=QLabel('Richiede un’app pubblica registrata in Microsoft Entra ID e autorizzazione Files.ReadWrite approvata dall’IT. Il file Excel deve contenere una tabella denominata come sopra, con intestazioni corrispondenti ai campi.'); note.setWordWrap(True); f.addRow(note)
        tabs.addTab(w,'OneDrive / Microsoft 365')
        buttons=QHBoxLayout(); save=QPushButton('SALVA IMPOSTAZIONI'); save.setObjectName('primary'); cancel=QPushButton('Annulla'); save.clicked.connect(self.save); cancel.clicked.connect(self.reject); buttons.addStretch(); buttons.addWidget(save); buttons.addWidget(cancel); root.addLayout(buttons)
    def pick(self,target,flt='',folder=False):
        p=QFileDialog.getExistingDirectory(self,'Seleziona cartella') if folder else QFileDialog.getOpenFileName(self,'Seleziona file','',flt)[0]
        if p: target.setText(p)
    def add_field(self):
        label,ok=QInputDialog.getText(self,'Nuovo campo','Etichetta campo:')
        if not ok or not label.strip(): return
        typ,ok=QInputDialog.getItem(self,'Tipo campo','Tipo:', ['Testo','Numerico'],0,False)
        if not ok:return
        key=re.sub(r'[^a-z0-9]+','_',label.lower()).strip('_') or 'campo_'+str(len(self.cfg['fields'])+1)
        if any(x['key']==key for x in self.cfg['fields']): key += '_'+uuid.uuid4().hex[:4]
        self.cfg['fields'].append({'key':key,'label':label.strip(),'type':'number' if typ=='Numerico' else 'text','required':True,'enabled':True})
        QListWidgetItem(f"{label.strip()}  |  {typ}  |  Obbligatorio",self.fields)
        cb=QCheckBox(label.strip()); cb.setChecked(True); self.printchecks[key]=cb; self.print_form.addRow(cb)
    def edit_field(self):
        i=self.fields.currentRow()
        if i<0:return
        x=self.cfg['fields'][i]; val,ok=QInputDialog.getText(self,'Modifica campo','Etichetta:',text=x['label'])
        if ok and val.strip():
            x['label']=val.strip(); self.fields.item(i).setText(f"{x['label']}  |  {x['type']}  |  Obbligatorio")
            cb=self.printchecks.get(x['key'])
            if cb: cb.setText(x['label'])
    def remove_field(self):
        i=self.fields.currentRow()
        if i<0:return
        if len(self.cfg['fields'])<=1: QMessageBox.warning(self,'Attenzione','Deve rimanere almeno un campo.'); return
        x=self.cfg['fields'].pop(i); self.fields.takeItem(i); cb=self.printchecks.pop(x['key'],None)
        if cb: self.print_form.removeRow(cb)
    def add_user(self):
        s,ok=QInputDialog.getText(self,'Nuovo utente','Codice utente:')
        if ok and s.strip() and s.strip() not in self.cfg['users']: self.users.addItem(s.strip())
    def remove_user(self):
        i=self.users.currentRow()
        if i>=0: self.users.takeItem(i)
    def save(self):
        c=self.cfg; c['show_title']=self.title_on.isChecked(); c['title']=self.title.text(); c['footer']=self.footer.text(); c['company_logo']=self.logo.text()
        c['photo_path']=self.photo.text(); c['excel_path']=self.xlsx.text(); c['camera_index']=self.cam.value(); c['users']=[self.users.item(i).text() for i in range(self.users.count())]
        c['print_fields']=[k for k,v in self.printchecks.items() if v.isChecked()]; c['print_qr']=self.qr.isChecked(); c['qr_payload']=self.qr_payload.currentText()
        c['font_size']=self.font.value(); c['bold']=self.bold.isChecked(); c['printer']=self.printer.text(); c['label_width_mm']=self.lw.value(); c['label_height_mm']=self.lh.value()
        c['graph_enabled']=self.gon.isChecked(); c['graph_client_id']=self.client.text().strip(); c['graph_tenant']=self.tenant.text().strip() or 'organizations'; c['graph_drive_path']=self.drivepath.text().strip(); c['graph_table']=self.table.text().strip() or 'Storico'
        save_config(c); self.cfg=c; self.accept()

STYLE='''
QWidget{background:#292d32;color:#f2f4f6;font-family:Segoe UI;font-size:10pt}
QLabel#brand{font-size:20pt;font-weight:700;padding:18px;color:white}
QLineEdit,QComboBox,QSpinBox,QDoubleSpinBox,QListWidget{background:#f4f5f6;color:#17191c;border:1px solid #68717b;border-radius:6px;padding:8px;selection-background-color:#2678df}
QPushButton{background:#414850;color:white;border:1px solid #59616b;border-radius:7px;padding:10px 16px;font-weight:600}
QPushButton:hover{background:#505a64} QPushButton#primary{background:#176bd1;border-color:#3288f0} QPushButton#capture{background:#18834f;border-color:#2aa66b;font-size:13pt;padding:16px} QPushButton#clear{background:#b73535;border-color:#dc4c4c;font-size:13pt;padding:16px}
QTabWidget::pane{border:1px solid #515962;border-radius:6px} QTabBar::tab{background:#373d44;padding:10px 14px;margin:2px} QTabBar::tab:selected{background:#176bd1}
QGroupBox{border:1px solid #515962;border-radius:8px;margin-top:12px;padding:12px;font-weight:700} QGroupBox::title{subcontrol-origin:margin;left:10px;padding:0 5px}
'''

class MainWindow(QMainWindow):
    def __init__(self,cfg,user):
        super().__init__(); self.cfg=cfg; self.user=user; self.cap=None; self.frame=None; self.record_id=None
        self.setWindowTitle(APP_NAME); self.resize(1320,800); self.setMinimumSize(1000,650); self.setStyleSheet(STYLE)
        central=QWidget(); self.setCentralWidget(central); root=QVBoxLayout(central)
        header=QHBoxLayout(); self.logo=QLabel('◢  LOGO AZIENDA'); self.logo.setStyleSheet('font-size:18pt;font-weight:700;padding:8px')
        if cfg['company_logo'] and Path(cfg['company_logo']).exists(): self.logo.setPixmap(QPixmap(cfg['company_logo']).scaledToHeight(55,Qt.SmoothTransformation))
        header.addWidget(self.logo)
        self.title=QLabel(cfg['title'] if cfg['show_title'] else ''); self.title.setStyleSheet('font-size:21pt;font-weight:700'); header.addWidget(self.title,1)
        self.userlabel=QLabel('Utente: '+user); header.addWidget(self.userlabel)
        gear=QPushButton('⚙'); gear.setFixedSize(52,48); gear.clicked.connect(self.open_settings); header.addWidget(gear); root.addLayout(header)
        body=QHBoxLayout(); root.addLayout(body,1)
        left=QVBoxLayout(); body.addLayout(left,0)
        self.formbox=QGroupBox('Dati Albero in Cera'); self.form=QFormLayout(self.formbox); left.addWidget(self.formbox,1)
        self.inputs={}; self.build_fields()
        self.capture_btn=QPushButton('📷  SCATTA FOTO'); self.capture_btn.setObjectName('capture'); self.capture_btn.clicked.connect(self.capture); left.addWidget(self.capture_btn)
        clear=QPushButton('▣  SVUOTA CAMPI'); clear.setObjectName('clear'); clear.clicked.connect(self.clear_fields); left.addWidget(clear)
        logout=QPushButton('LOGOUT'); logout.clicked.connect(self.logout); left.addWidget(logout)
        right=QVBoxLayout(); body.addLayout(right,1); self.preview=QLabel('ANTEPRIMA FOTOCAMERA\n\nCollegare una fotocamera USB'); self.preview.setAlignment(Qt.AlignCenter); self.preview.setMinimumSize(600,420); self.preview.setStyleSheet('background:#15181b;border:1px solid #59616b;border-radius:8px;color:#aab1b9'); right.addWidget(self.preview,1)
        self.status=QLabel('● Avvio fotocamera…'); root.addWidget(self.status)
self.daily_count=QLabel('Fusioni registrate oggi: --')
root.addWidget(self.daily_count)
        self.footer=QLabel(cfg['footer']); self.footer.setAlignment(Qt.AlignCenter); self.footer.setStyleSheet('color:#aeb5bd;padding:7px;border-top:1px solid #4b525a'); root.addWidget(self.footer)
        self.timer=QTimer(self); self.timer.timeout.connect(self.update_camera); self.timer.start(33); self.start_camera()
        self.refresh_daily_count()
    def refresh_daily_count(self):
        try:
            if self.cfg.get('graph_enabled'):
                count=GraphExcel(self.cfg).count_today()
            else:
                from openpyxl import load_workbook
                path=Path(self.cfg['excel_path']); count=0
                if path.exists():
                    ws=load_workbook(path,read_only=True,data_only=True).active
                    today=datetime.now().strftime('%Y-%m-%d')
                    count=sum(1 for row in ws.iter_rows(min_row=2,values_only=True) if len(row)>1 and str(row[1])[:10]==today)
            self.daily_count.setText(f'Fusioni registrate oggi: {count}')
        except Exception:
            self.daily_count.setText('Fusioni registrate oggi: --')
    def build_fields(self):
        for i in reversed(range(self.form.rowCount())): self.form.removeRow(i)
        self.inputs={}
        for f in self.cfg['fields']:
            if not f.get('enabled',True):continue
            edit=QLineEdit(); edit.setPlaceholderText('Inserisci valore…')
            if f['type']=='number': edit.setPlaceholderText('0,00'); edit.setValidator(None)
            self.inputs[f['key']]=edit; self.form.addRow(f['label']+(' *' if f.get('required') else ''),edit)
    def start_camera(self):
        if cv2 is None: self.status.setText('● OpenCV non disponibile'); return
        self.cap=cv2.VideoCapture(int(self.cfg['camera_index']),cv2.CAP_DSHOW if os.name=='nt' else 0)
        if self.cap.isOpened(): self.status.setText('● Fotocamera collegata')
        else:self.status.setText('● Fotocamera non rilevata')
    def update_camera(self):
        if self.cap and self.cap.isOpened():
            ok,frame=self.cap.read()
            if ok:
                self.frame=frame; rgb=cv2.cvtColor(frame,cv2.COLOR_BGR2RGB); h,w,ch=rgb.shape
                q=QImage(rgb.data,w,h,ch*w,QImage.Format_RGB888).copy(); self.preview.setPixmap(QPixmap.fromImage(q).scaled(self.preview.size(),Qt.KeepAspectRatio,Qt.SmoothTransformation))
    def collect(self):
        data={}
        for f in self.cfg['fields']:
            if not f.get('enabled',True):continue
            v=self.inputs[f['key']].text().strip()
            if f.get('required') and not v: raise ValueError(f"Il campo '{f['label']}' è obbligatorio.")
            if f['type']=='number' and v:
                try: data[f['key']]=float(v.replace(',','.'))
                except ValueError: raise ValueError(f"Il campo '{f['label']}' deve contenere un numero.")
            else:data[f['key']]=v
        return data
    def capture(self):
        try:data=self.collect()
        except ValueError as e: QMessageBox.warning(self,'Dati mancanti o non validi',str(e)); return
        if self.frame is None: QMessageBox.warning(self,'Fotocamera','Nessuna immagine disponibile dalla fotocamera.'); return
        self.pending_data=data; self.pending_frame=self.frame.copy()
        dlg=QDialog(self); dlg.setWindowTitle('Conferma scatto'); dlg.resize(760,560); lay=QVBoxLayout(dlg)
        rgb=cv2.cvtColor(self.pending_frame,cv2.COLOR_BGR2RGB); h,w,ch=rgb.shape; q=QImage(rgb.data,w,h,ch*w,QImage.Format_RGB888).copy(); im=QLabel(); im.setAlignment(Qt.AlignCenter); im.setPixmap(QPixmap.fromImage(q).scaled(720,440,Qt.KeepAspectRatio,Qt.SmoothTransformation)); lay.addWidget(im)
        row=QHBoxLayout(); yes=QPushButton('CONFERMA'); yes.setObjectName('primary'); no=QPushButton('ANNULLA'); yes.clicked.connect(dlg.accept); no.clicked.connect(dlg.reject); row.addWidget(yes); row.addWidget(no); lay.addLayout(row)
        if dlg.exec()==QDialog.Accepted:self.commit(data,self.pending_frame)
    def commit(self,data,frame):
        now=datetime.now(); rid=str(uuid.uuid4()); stamp=now.strftime('%Y%m%d_%H%M%S_%f')
        fusion=safe_name(data.get('nr_fusione','fusione')); cyl=safe_name(data.get('nr_cilindro','cilindro'))
        folder=Path(self.cfg['photo_path'])/now.strftime('%Y')/now.strftime('%m')/fusion; folder.mkdir(parents=True,exist_ok=True)
        photo=folder/f'{fusion}_{cyl}_{stamp}.jpg'
        if not cv2.imwrite(str(photo),frame): QMessageBox.critical(self,'Errore','Impossibile salvare la fotografia.'); return
        row=[rid,now.strftime('%Y-%m-%d'),now.strftime('%H:%M:%S'),self.user]
        for f in self.cfg['fields']: row.append(data.get(f['key'],''))
        row += [str(photo)]
        try:
            if self.cfg['graph_enabled']:
                GraphExcel(self.cfg).append(row)
            else:
                self.append_local_excel(row)
        except Exception as e:
            try: photo.unlink(missing_ok=True)
            except Exception: pass
            QMessageBox.critical(self,'Errore registrazione Excel',f'La registrazione Excel non è riuscita: nessun dato è stato confermato e la foto temporanea è stata rimossa.\n\n{e}\n\nRiprova quando la connessione sarà disponibile.')
            return
        try:self.print_label(data,rid)
        except Exception as e: QMessageBox.warning(self,'Stampa non riuscita',f'Dati e fotografia salvati, ma la stampa è fallita:\n{e}')
        self.refresh_daily_count()
        QMessageBox.information(self,'Registrazione completata',f'Fotografia salvata, dati registrati e stampa avviata.\nID: {rid}')
        self.clear_fields()
    def append_local_excel(self,row):
        from openpyxl import Workbook, load_workbook
        p=Path(self.cfg['excel_path']); p.parent.mkdir(parents=True,exist_ok=True)
        headers=['ID_RECORD','DATA','ORA','COD_UTENTE']+[f['label'] for f in self.cfg['fields']]+['PERCORSO_FOTO']
        if p.exists(): wb=load_workbook(p); ws=wb.active
        else: wb=Workbook(); ws=wb.active; ws.title='Storico'; ws.append(headers)
        # Advisory local lock; for multi-PC use Graph, not a synced workbook.
        lock=p.with_suffix(p.suffix+'.lock')
        fd=os.open(str(lock),os.O_CREAT|os.O_EXCL|os.O_WRONLY)
        try:
            os.write(fd,str(os.getpid()).encode()); os.close(fd); ws.append(row); wb.save(p)
        finally:
            try:os.close(fd)
            except:pass
            try:lock.unlink()
            except:pass
    def print_label(self,data,rid):
        if not self.cfg['printer']:return
        from PySide6.QtPrintSupport import QPrinter, QPrinterInfo
        from PySide6.QtGui import QTextDocument
        from PySide6.QtCore import QMarginsF, QSizeF
        from PySide6.QtGui import QPageSize
        names=[p.printerName() for p in QPrinterInfo.availablePrinters()]
        if self.cfg['printer'] not in names: raise RuntimeError('Stampante non trovata: '+self.cfg['printer'])
        printer=QPrinter(QPrinter.HighResolution); printer.setPrinterName(self.cfg['printer']); printer.setPageSize(QPageSize(QSizeF(self.cfg['label_width_mm'],self.cfg['label_height_mm']),QPageSize.Unit.Millimeter,'DYMO label')); printer.setPageMargins(QMarginsF(1,1,1,1))
        lines=[]
        for f in self.cfg['fields']:
            if f['key'] in self.cfg['print_fields'] and data.get(f['key']) not in ('',None): lines.append(f"<div>{f['label']}: {data[f['key']]}</div>")
        if self.cfg['print_qr']:
            import qrcode, base64
            payload=rid if self.cfg['qr_payload']=='record_id' else json.dumps(data,ensure_ascii=False) if self.cfg['qr_payload']=='dati registrazione' else f"{data.get('nr_fusione','')}|{data.get('nr_cilindro','')}"
            img=qrcode.make(payload); b=__import__('io').BytesIO(); img.save(b,format='PNG'); src=base64.b64encode(b.getvalue()).decode(); lines.append(f'<img width="90" height="90" src="data:image/png;base64,{src}"/>')
        weight='bold' if self.cfg['bold'] else 'normal'; html=f"<html><body style='font-family:Arial;font-size:{self.cfg['font_size']}pt;font-weight:{weight};text-align:center'>"+''.join(lines)+'</body></html>'
        doc=QTextDocument(); doc.setHtml(html); doc.print_(printer)
    def clear_fields(self):
        for x in self.inputs.values():x.clear()
    def open_settings(self):
        pw,ok=QInputDialog.getText(self,'Autorizzazione','Password impostazioni:',QLineEdit.Password)
        if not ok:return
        if pw!='123_CERE': QMessageBox.warning(self,'Accesso negato','Password non corretta.'); return
        d=SettingsDialog(self.cfg)
        if d.exec()==QDialog.Accepted:
            self.cfg=d.cfg; self.title.setText(self.cfg['title'] if self.cfg['show_title'] else ''); self.footer.setText(self.cfg['footer']); self.build_fields()
            self.logo.setText('SILVER SPA')
            if self.cfg['company_logo'] and Path(self.cfg['company_logo']).exists():self.logo.setPixmap(QPixmap(self.cfg['company_logo']).scaledToHeight(55,Qt.SmoothTransformation))
            if self.cap:self.cap.release()
            self.start_camera()
    def logout(self):
        if self.cap:self.cap.release()
        self.close(); self.next_login=True
    def closeEvent(self,event):
        if self.cap:self.cap.release()
        event.accept()

def main():
    app=QApplication(sys.argv); app.setApplicationName(APP_NAME); cfg=load_config()
    while True:
        login=LoginDialog(cfg)
        if login.exec()!=QDialog.Accepted: break
        w=MainWindow(cfg,login.user_code); w.next_login=False; w.show(); app.exec() if False else None
        # Run the main event loop once; logout requests a fresh login.
        app.exec()
        if not getattr(w,'next_login',False): break
        cfg=load_config()
    return 0

if __name__=='__main__': raise SystemExit(main())

