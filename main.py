#ZDTAKİP UYGULAMASIDIR
import json
import os
import shutil
from datetime import datetime
from kivy.app import App
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.popup import Popup
from kivy.uix.spinner import Spinner
from kivy.uix.label import Label
from kivy.uix.button import Button
from kivy.uix.textinput import TextInput
from kivy.uix.checkbox import CheckBox
from kivy.uix.scrollview import ScrollView
from kivy.uix.gridlayout import GridLayout
from kivy.core.window import Window
from kivy.lang import Builder
from kivy.graphics import Color, RoundedRectangle, Rectangle, Line
from kivy.metrics import dp
from kivy.uix.filechooser import FileChooserListView
from kivy.clock import Clock
from kivy.uix.tabbedpanel import TabbedPanel, TabbedPanelItem
from kivy.utils import platform

# ---- pandas yerine hafif openpyxl katmanı (APK derlemesini kolaylaştırır) ----
class _PD:
    class _Series(list):
        def tolist(self):
            return list(self)

    class DataFrame:
        def __init__(self, data=None):
            self.columns = []
            self._cols = {}
            if isinstance(data, dict):
                self.columns = list(data.keys())
                for k, v in data.items():
                    self._cols[k] = list(v)
            elif data:
                for row in data:
                    for k in row:
                        if k not in self._cols:
                            self.columns.append(k)
                            self._cols[k] = []
                for row in data:
                    for k in self.columns:
                        self._cols[k].append(row.get(k))
            self._n = max((len(v) for v in self._cols.values()), default=0)

        def __getitem__(self, col):
            return _PD._Series(self._cols[col])

        def iterrows(self):
            for i in range(self._n):
                yield i, {k: self._cols[k][i] for k in self.columns}

        def to_excel(self, writer, sheet_name='Sheet1', index=False):
            ws = writer.book.create_sheet(sheet_name)
            if self.columns:
                ws.append(list(self.columns))
                for i in range(self._n):
                    ws.append([self._cols[k][i] for k in self.columns])

    class ExcelWriter:
        def __init__(self, path, engine=None):
            from openpyxl import Workbook
            self.path = path
            self.book = Workbook()
            self.book.remove(self.book.active)
        def close(self):
            if not self.book.sheetnames:
                self.book.create_sheet('Sheet1')
            self.book.save(self.path)
        def __enter__(self):
            return self
        def __exit__(self, *a):
            self.close()

    class ExcelFile:
        def __init__(self, path):
            from openpyxl import load_workbook
            self.book = load_workbook(path, data_only=True, read_only=False)
            self.sheet_names = list(self.book.sheetnames)

    @staticmethod
    def read_excel(xls, sheet_name):
        rows = list(xls.book[sheet_name].iter_rows(values_only=True))
        if not rows:
            return _PD.DataFrame({})
        header = [str(c).strip() if c is not None else '' for c in rows[0]]
        data = {h: [] for h in header}
        for r in rows[1:]:
            for i, h in enumerate(header):
                data[h].append(r[i] if i < len(r) else None)
        return _PD.DataFrame(data)

    @staticmethod
    def isna(v):
        return v is None or (isinstance(v, float) and v != v)

    @staticmethod
    def notna(v):
        return not _PD.isna(v)

pd = _PD()
# -------------------------------------------------------------------------

# Görsel oluşturma için Pillow kütüphanesi
try:
    from PIL import Image, ImageDraw, ImageFont
except ImportError:
    pass

def get_external_storage_path():
    if platform == 'android':
        try:
            from android.storage import primary_external_storage_path
            return primary_external_storage_path()
        except ImportError:
            return os.path.expanduser('~')
    return os.path.expanduser('~')

Builder.load_string('''
<YuvarlakButton@Button>:
    background_color: (0,0,0,0)
    canvas.before:
        Color:
            rgba: (0.2, 0.6, 1, 1) if self.state == 'normal' else (0.1, 0.5, 0.9, 1)
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [35,]
<YuvarlakSpinner@Spinner>:
    background_color: (0,0,0,0)
    canvas.before:
        Color:
            rgba: (0.9, 0.9, 0.9, 1)
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [35,]
<YuvarlakTextInput@TextInput>:
    background_color: (0.3,0.5,0.7,1)
    foreground_color: (0, 0, 0, 1)
    hint_text_color: (0.5, 0.5, 0.5, 1)
    padding: [10, (self.height - self.line_height)/2]
    halign: 'center'
    canvas.before:
        Color:
            rgba: (0.8, 0.8, 0.8, 1)
        Line:
            width: 1
            rounded_rectangle: (self.x, self.y, self.width, self.height, 10)
<BeyazPopup@Popup>:
    background: ''
    background_color: [0.98, 0.98, 0.96, 1]
    separator_height: 0
    canvas.before:
        Color:
            rgba: 0.98, 0.98, 0.96, 1
        Rectangle:
            pos: self.pos
            size: self.size
        Color:
            rgba: 0.8, 0.8, 0.8, 1
        Line:
            width: 1
            rectangle: (self.x, self.y, self.width, self.height)
<KlasorSecimPopup>:
    title: 'Yedek Klasörü Seçin'
    size_hint: (0.9, 0.9)
    BoxLayout:
        orientation: 'vertical'
        FileChooserListView:
            id: file_chooser
            path: '.'
            filters: []
            dirselectable: True
            multiselect: False
        BoxLayout:
            size_hint_y: None
            height: 50
            YuvarlakButton:
                text: 'İptal'
                on_press: root.dismiss()
            YuvarlakButton:
                text: 'Seç'
                on_press: root.select_folder(file_chooser.path)
<DosyaSecimPopup>:
    title: 'Dosya Seçin'
    size_hint: (0.9, 0.9)
    BoxLayout:
        orientation: 'vertical'
        FileChooserListView:
            id: file_chooser
            path: '.'
        BoxLayout:
            size_hint_y: None
            height: 100
            YuvarlakButton:
                text: 'İptal'
                on_press: root.dismiss()
            YuvarlakButton:
                text: 'Seç'
                on_press: root.select_file(file_chooser.selection)
<AnaEkran>:
    orientation: 'vertical'
    padding: 10
    spacing: 10
    canvas.before:
        Color:
            rgba: 0.98,0.98,0.96,1
        Rectangle:
            pos: self.pos
            size: self.size
    BoxLayout:
        orientation: 'horizontal'
        size_hint_y: 0.1
        spacing: 10
        YuvarlakTextInput:
            id: ogrenci_ara
            hint_text: 'Ögrenci Ara'
            multiline: False
            on_text_validate: root.ogrenci_listesi_guncelle()
        YuvarlakSpinner:
            id: sinif_spinner
            text: 'Sınıf'
            values: ['Tümü', '5', '6', '7', '8', '9', '10', '11', '12', 'M1', 'M2', 'M3', 'M4', 'MT', 'G1', 'G2', 'G3', 'GT']
            background_color: (0.9, 0.9, 0.9, 1)
            color: (1,1,1,1)
        YuvarlakSpinner:
            id: grup_spinner
            text: 'Grup'
            values: ['Tümü', '1', '2', '3', '4', '5', '6']
            background_color: (0.9,0.9,0.9,1)
            color: (1,1,1,1)
        YuvarlakButton:
            text: ' ZD '
            size_hint_x: 0.5
            on_press: root.ogrenci_listesi_guncelle()
    BoxLayout:
        orientation: 'horizontal'
        size_hint_y: 0.05
        spacing: 10
        Label:
            text: 'Seçili: 0'
            id: secili_sayisi
            size_hint_x: 0.3
            color: (0, 0, 0, 1)
            bold: True
        YuvarlakButton:
            text: 'Tüm Seç'
            bold: True
            size_hint_x: 0.35
            on_press: root.tumunu_sec()
        YuvarlakButton:
            text: 'Seç İpt'
            bold: True
            size_hint_x: 0.35
            on_press: root.secimi_temizle()
    ScrollView:
        bar_width: 10
        bar_color: (0, 0, 0, 0.5)
        GridLayout:
            id: ogrenci_listesi
            cols: 1
            size_hint_y: None
            height: self.minimum_height
            spacing: 10
    BoxLayout:
        orientation: 'horizontal'
        size_hint_y: 0.1
        spacing: 10
        YuvarlakButton:
            text: 'Kişi'
            bold: True
            canvas.before:
                Color:
                    rgba: (0.2, 0.8, 0.2, 1) if self.state == 'normal' else (0.1, 0.7, 0.1, 1)
                RoundedRectangle:
                    pos: self.pos
                    size: self.size
                    radius: [35,]
            on_press: root.kisi_yonet_popup()
        YuvarlakButton:
            text: 'Konu'
            bold: True
            canvas.before:
                Color:
                    rgba: (0.82, 0.71, 0.55, 1) if self.state == 'normal' else (0.72, 0.61, 0.45, 1)
                RoundedRectangle:
                    pos: self.pos
                    size: self.size
                    radius: [35,]
            on_press: root.konu_yonet_popup()
        YuvarlakButton:
            text: 'Konu Ata'
            bold: True
            font_size: '14sp'
            canvas.before:
                Color:
                    rgba: (0.2, 0.6, 1, 1) if self.state == 'normal' else (0.1, 0.5, 0.9, 1)
                RoundedRectangle:
                    pos: self.pos
                    size: self.size
                    radius: [35,]
            on_press: root.konu_ata()
        YuvarlakButton:
            text: 'Yedek'
            bold: True
            canvas.before:
                Color:
                    rgba: (0.55, 0.27, 0.07, 1) if self.state == 'normal' else (0.45, 0.17, 0.0, 1)
                RoundedRectangle:
                    pos: self.pos
                    size: self.size
                    radius: [35,]
            on_press: root.yedek_popup()
        YuvarlakButton:
            id: ex_button
            text: 'EX'
            bold: True
            font_size: '18sp'
            color: (1, 1, 1, 1)
            canvas.before:
                Color:
                    rgba: (1, 0, 0, 1) if self.state == 'normal' else (0.8, 0, 0, 1)
                RoundedRectangle:
                    pos: self.pos
                    size: self.size
                    radius: [35,]
            on_press: root.ex_kisa_basma()
            on_release: root.ex_uzun_basma()

<OgrenciDuzenlePopup>:
    title: 'Öğrenci Düzenle'
    size_hint: 0.8, 0.7
    BoxLayout:
        orientation: 'vertical'
        padding: 10
        spacing: 10
        canvas.before:
            Color:
                rgba: 1, 1, 1, 1
            Rectangle:
                pos: self.pos
                size: self.size
        BoxLayout:
            size_hint_y: 0.15
            Label:
                text: 'Ad:'
                bold: True
                color: (0, 0, 0, 1)
            YuvarlakTextInput:
                id: ad_input
        BoxLayout:
            size_hint_y: 0.15
            Label:
                text: 'Soyad:'
                bold: True
                color: (0, 0, 0, 1)
            YuvarlakTextInput:
                id: soyad_input
        BoxLayout:
            size_hint_y: 0.35
            BoxLayout:
                orientation: 'vertical'
                spacing: 5
                Label:
                    text: 'Sınıf/Grup:'
                    bold: True
                    color: (0, 0, 0, 1)
                YuvarlakSpinner:
                    id: sinif_spinner
                    text: '5'
                    values: ['5', '6', '7', '8', '9', '10', '11', '12', 'M1', 'M2', 'M3', 'M4', 'MT', 'G1', 'G2', 'G3', 'GT']
                    color: (0, 0, 0, 1)
            BoxLayout:
                orientation: 'vertical'
                spacing: 5
                Label:
                    text: 'Grup:'
                    bold: True
                    color: (0, 0, 0, 1)
                YuvarlakSpinner:
                    id: grup_spinner
                    text: '1'
                    values: ['1', '2', '3', '4', '5', '6']
                    color: (0, 0, 0, 1)
        ScrollView:
            canvas.before:
                Color:
                    rgba: 1, 1, 1, 1
                Rectangle:
                    pos: self.pos
                    size: self.size
            GridLayout:
                id: konular_container
                cols: 1
                size_hint_y: None
                height: self.minimum_height
                spacing: 5
        BoxLayout:
            size_hint_y: 0.15
            spacing: 10
            YuvarlakButton:
                text: 'İptal'
                on_press: root.dismiss()
            YuvarlakButton:
                text: 'Sil'
                on_press: root.sil_onay()
            YuvarlakButton:
                text: 'Kaydet'
                on_press: root.kaydet()
''')

class KlasorSecimPopup(Popup):
    def __init__(self, callback, **kwargs):
        super().__init__(**kwargs)
        self.callback = callback
        self.ids.file_chooser.path = get_external_storage_path()

    def select_folder(self, path):
        if self.ids.file_chooser.selection:
            selected_path = self.ids.file_chooser.selection[0]
        else:
            selected_path = path
        if os.path.isfile(selected_path):
            selected_path = os.path.dirname(selected_path)
        self.callback(selected_path)
        self.dismiss()

class DosyaSecimPopup(Popup):
    def __init__(self, file_type='json', callback=None, **kwargs):
        super().__init__(**kwargs)
        self.file_type = file_type
        self.callback = callback
        self.ids.file_chooser.path = get_external_storage_path()
        if file_type == 'json':
            self.ids.file_chooser.filters = ['*.json']
        elif file_type == 'excel':
            self.ids.file_chooser.filters = ['*.xlsx']

    def select_file(self, selection):
        if selection:
            self.callback(selection[0])
            self.dismiss()

class DataManager:
    def __init__(self):
        self.data_file = 'ZDtakip_data.json'
        self.backup_dir = 'backups'
        self.load_data()

    def load_data(self):
        if os.path.exists(self.data_file):
            with open(self.data_file, 'r', encoding='utf-8') as f:
                self.data = json.load(f)
        else:
            self.data = {'ogrenciler': {}, 'konular': {}, 'ayarlar': {'backup_dir': 'backups', 'otomatik_yedek': True, 'yedek_sikligi': 7}}
        
        if 'ayarlar' not in self.data:
            self.data['ayarlar'] = {'backup_dir': 'backups', 'otomatik_yedek': True, 'yedek_sikligi': 7}
        self.backup_dir = self.data['ayarlar'].get('backup_dir', 'backups')
        if not os.path.exists(self.backup_dir):
            os.makedirs(self.backup_dir)

    def save_data(self):
        with open(self.data_file, 'w', encoding='utf-8') as f:
            json.dump(self.data, f, ensure_ascii=False, indent=4)

    def get_next_ogrenci_id(self):
        ids = [int(i) for i in self.data['ogrenciler'].keys()]
        return str(max(ids, default=0) + 1)

    def yedek_al(self, backup_path):
        try:
            with open(backup_path, 'w', encoding='utf-8') as f:
                json.dump(self.data, f, ensure_ascii=False, indent=4)
            return True
        except: return False

    def yedekten_geri_yukle(self, backup_path):
        try:
            with open(backup_path, 'r', encoding='utf-8') as f:
                self.data = json.load(f)
            self.save_data()
            return True
        except: return False

    def excel_yedek_al(self, backup_path):
        try:
            writer = pd.ExcelWriter(backup_path, engine='openpyxl')
            ogrenci_list = []
            for oid, o in self.data['ogrenciler'].items():
                ogrenci_list.append({
                    'ID': oid, 'Ad': o.get('ad',''), 'Soyad': o.get('soyad',''),
                    'Sınıf': o.get('sinif',''), 'Özel Grup': o.get('ozel_grup',''),
                    'Grup': o.get('grup',''), 'İşlenen Konular': ",".join(o.get('islenen_konular', []))
                })
            pd.DataFrame(ogrenci_list).to_excel(writer, sheet_name='Ogrenciler', index=False)
            konu_list = []
            for sinif, konular in self.data['konular'].items():
                for k in konular:
                    konu_list.append({'Sınıf': sinif, 'Konu ID': k['id'], 'Başlık': k['baslik']})
            pd.DataFrame(konu_list).to_excel(writer, sheet_name='Konular', index=False)
            writer.close()
            return True
        except: return False

    def excel_konu_yedek_al(self, backup_path):
        """Her sınıf için yan yana ID ve Başlık sütunlarıyla konu yedeği oluşturur."""
        try:
            siniflar = list(self.data.get('konular', {}).keys())
            kolonlar = {}
            max_satir = 0
            for sinif in siniflar:
                konular = self.data.get('konular', {}).get(sinif, [])
                ids = [k.get('id', '') for k in konular]
                basliklar = [str(k.get('baslik', '')).strip() for k in konular]
                kolonlar[f'{sinif} - ID'] = ids
                kolonlar[f'{sinif} - Başlık'] = basliklar
                max_satir = max(max_satir, len(konular))

            df = pd.DataFrame({
                ad: degerler + [''] * (max_satir - len(degerler))
                for ad, degerler in kolonlar.items()
            })
            with pd.ExcelWriter(backup_path, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name='Konular', index=False)
                aciklama = pd.DataFrame({'Açıklama': [
                    'Her sınıf iki sütundan oluşur: Sınıf - ID ve Sınıf - Başlık.',
                    'Mevcut konuyu değiştirirken ID sütunundaki numarayı koruyun.',
                    'Konu silmek için ilgili ID ve Başlık hücrelerini boş bırakın.',
                    'Yeni konu için Başlık sütununa başlık yazın; ID boş kalırsa program otomatik ID verir.',
                    'İsterseniz yeni konuya ID sütununda benzersiz bir numara verebilirsiniz.'
                ]})
                aciklama.to_excel(writer, sheet_name='Kullanım', index=False)
            return True
        except Exception:
            return False

    def excelden_yukle(self, file_path):
        """Eski üç sütunlu, tek sütunlu ve yeni ID/Başlık çift sütunlu Excel'i yükler."""
        try:
            xls = pd.ExcelFile(file_path)
            if 'Ogrenciler' in xls.sheet_names:
                df = pd.read_excel(xls, 'Ogrenciler')
                gerekli = {'ID', 'Ad', 'Soyad', 'Sınıf', 'Grup', 'İşlenen Konular'}
                if not gerekli.issubset(df.columns):
                    return False, 'Ogrenciler sayfasında gerekli sütunlar eksik.'
                yeni_ogrenciler = {}
                for _, row in df.iterrows():
                    if pd.isna(row['ID']):
                        continue
                    oid = str(row['ID']).strip()
                    yeni_ogrenciler[oid] = {
                        'ad': '' if pd.isna(row['Ad']) else str(row['Ad']).strip(),
                        'soyad': '' if pd.isna(row['Soyad']) else str(row['Soyad']).strip(),
                        'sinif': '' if pd.isna(row['Sınıf']) else str(row['Sınıf']).strip(),
                        'ozel_grup': str(row['Özel Grup']).strip() if 'Özel Grup' in df.columns and pd.notna(row['Özel Grup']) else '',
                        'grup': '' if pd.isna(row['Grup']) else str(row['Grup']).strip(),
                        'islenen_konular': [x.strip() for x in str(row['İşlenen Konular']).split(',') if x.strip()] if pd.notna(row['İşlenen Konular']) else []
                    }
                self.data['ogrenciler'] = yeni_ogrenciler

            if 'Konular' in xls.sheet_names:
                dfk = pd.read_excel(xls, 'Konular')
                sutunlar = [str(c).strip() for c in dfk.columns]
                yeni_konular = {}
                hatalar = []

                # Yeni biçim: "5 - ID" ve "5 - Başlık" çiftleri.
                ciftler = {}
                for c in sutunlar:
                    if c.endswith(' - ID'):
                        sinif = c[:-5].strip()
                        baslik_sutunu = f'{sinif} - Başlık'
                        if baslik_sutunu in sutunlar:
                            ciftler[sinif] = (c, baslik_sutunu)
                if ciftler:
                    for sinif, (id_sutunu, baslik_sutunu) in ciftler.items():
                        kayitlar = []
                        kullanilan_idler = set()
                        sonraki_id = 1
                        for satir_no, (id_degeri, baslik_degeri) in enumerate(zip(dfk[id_sutunu], dfk[baslik_sutunu]), start=2):
                            if pd.isna(baslik_degeri) or not str(baslik_degeri).strip():
                                continue
                            baslik = str(baslik_degeri).strip()
                            konu_id = None
                            if not pd.isna(id_degeri) and str(id_degeri).strip():
                                try:
                                    konu_id = int(float(id_degeri))
                                except (TypeError, ValueError):
                                    hatalar.append(f'{sinif} sütununda {satir_no}. satır ID değeri geçersiz')
                                    continue
                            if konu_id is None:
                                while sonraki_id in kullanilan_idler:
                                    sonraki_id += 1
                                konu_id = sonraki_id
                            if konu_id <= 0 or konu_id in kullanilan_idler:
                                hatalar.append(f'{sinif} sütununda {satir_no}. satır ID değeri tekrar ediyor veya geçersiz')
                                continue
                            kullanilan_idler.add(konu_id)
                            sonraki_id = max(sonraki_id, konu_id + 1)
                            kayitlar.append({'id': konu_id, 'baslik': baslik})
                        if kayitlar:
                            yeni_konular[sinif] = kayitlar
                # Eski biçim: Sınıf | Konu ID | Başlık.
                elif {'Sınıf', 'Konu ID', 'Başlık'}.issubset(set(dfk.columns)):
                    for satir_no, row in dfk.iterrows():
                        if pd.isna(row['Sınıf']) or pd.isna(row['Konu ID']) or pd.isna(row['Başlık']):
                            continue
                        sinif = str(row['Sınıf']).strip()
                        try:
                            konu_id = int(float(row['Konu ID']))
                        except (TypeError, ValueError):
                            hatalar.append(f'{satir_no + 2}. satırdaki Konu ID geçersiz')
                            continue
                        yeni_konular.setdefault(sinif, []).append({'id': konu_id, 'baslik': str(row['Başlık']).strip()})
                # Önceki tek sütunlu biçim: sınıf sütunlarında "ID: Başlık".
                else:
                    for sinif_sutunu in dfk.columns:
                        sinif = str(sinif_sutunu).strip()
                        kayitlar = []
                        kullanilan_idler = set()
                        sonraki_id = 1
                        for deger in dfk[sinif_sutunu].tolist():
                            if pd.isna(deger) or not str(deger).strip():
                                continue
                            metin = str(deger).strip()
                            konu_id, baslik = None, metin
                            if ':' in metin:
                                ilk, kalan = metin.split(':', 1)
                                try:
                                    konu_id, baslik = int(float(ilk.strip())), kalan.strip()
                                except ValueError:
                                    pass
                            if konu_id is None:
                                while sonraki_id in kullanilan_idler:
                                    sonraki_id += 1
                                konu_id = sonraki_id
                            if konu_id > 0 and konu_id not in kullanilan_idler and baslik:
                                kullanilan_idler.add(konu_id)
                                sonraki_id = max(sonraki_id, konu_id + 1)
                                kayitlar.append({'id': konu_id, 'baslik': baslik})
                        if kayitlar:
                            yeni_konular[sinif] = kayitlar

                if hatalar:
                    return False, 'Excel yüklenmedi: ' + '; '.join(hatalar[:3])
                self.data['konular'] = yeni_konular

            self.save_data()
            return True, 'Excel’den son düzenlenmiş konu listesi yüklendi.'
        except Exception as e:
            return False, f'Excel yüklenemedi: {e}'

    def get_istatistikler(self):
        istatistikler = {'toplam_ogrenci': len(self.data['ogrenciler']), 'sinif_bazli': {}, 'toplam_konular': 0, 'tamamlanan_konular': 0}
        for ogrenci in self.data['ogrenciler'].values():
            sinif = ogrenci.get('ozel_grup') or ogrenci.get('sinif', 'Bilinmiyor')
            if sinif not in istatistikler['sinif_bazli']: istatistikler['sinif_bazli'][sinif] = 0
            istatistikler['sinif_bazli'][sinif] += 1
            sinif_konulari = self.data['konular'].get(sinif, [])
            istatistikler['toplam_konular'] += len(sinif_konulari)
            istatistikler['tamamlanan_konular'] += len(ogrenci.get('islenen_konular', []))
        return istatistikler

def make_rounded(widget, radius=[35,], color=None):
    if color is None:
        color = getattr(widget, 'background_color', (0.2, 0.6, 1, 1))
    widget.background_color = (0, 0, 0, 0)
    with widget.canvas.before:
        Color(rgba=color)
        widget.rounded_rect = RoundedRectangle(pos=widget.pos, size=widget.size, radius=radius)
    def update_rect(instance, value):
        instance.rounded_rect.pos = instance.pos
        instance.rounded_rect.size = instance.size
    widget.bind(pos=update_rect, size=update_rect)
    return widget

def sinif_grup_key(ogrenci):
    sinif = ogrenci.get('sinif', '0')
    grup = int(ogrenci.get('grup', '0'))
    try: sinif_val = int(sinif)
    except: sinif_val = 999
    return (sinif_val, grup, ogrenci.get('ad',''), ogrenci.get('soyad',''))

class BeyazPopup(Popup):
    pass

class YedekPopup(BeyazPopup):
    def __init__(self, data_manager, **kwargs):
        super().__init__(**kwargs)
        self.data_manager = data_manager; self.title = 'Yedek İşlemleri'; self.size_hint = (0.9,0.8)
        tab_panel = TabbedPanel(do_default_tab=False)
        json_tab = TabbedPanelItem(text='JSON')
        layout_json = BoxLayout(orientation='vertical', padding=10, spacing=10)
        self.json_durum = Label(text='Hazır', color=(1,1,1,1), size_hint_y=0.1)
        btn_json_yedek = Button(text='JSON Yedek Al', size_hint_y=0.2); make_rounded(btn_json_yedek, color=(0.3,1,1,1))
        btn_json_yedek.bind(on_press=self.json_yedek_al)
        btn_json_geri = Button(text='JSON Geri Yükle', size_hint_y=0.2); make_rounded(btn_json_geri, color=(0.3,1,1,1))
        btn_json_geri.bind(on_press=self.json_geri_yukle)
        layout_json.add_widget(btn_json_yedek); layout_json.add_widget(btn_json_geri); layout_json.add_widget(self.json_durum)
        json_tab.add_widget(layout_json)
        excel_tab = TabbedPanelItem(text='Excel')
        layout_excel = BoxLayout(orientation='vertical', padding=10, spacing=10)
        self.excel_durum = Label(text='Hazır', color=(1,1,1,1), size_hint_y=0.1)
        row1 = BoxLayout(spacing=10, size_hint_y=0.25)
        btn_konu_yedek = Button(text='Konu Yedek Al'); make_rounded(btn_konu_yedek, color=(0.8, 0.4, 0.8, 1))
        btn_konu_yedek.bind(on_press=self.xlsx_konu_yedek_al)
        btn_konu_geri = Button(text='Konu Geri Yükle'); make_rounded(btn_konu_geri, color=(0.8, 0.4, 0.8, 1))
        btn_konu_geri.bind(on_press=self.xlsx_geri_yukle)
        row1.add_widget(btn_konu_yedek); row1.add_widget(btn_konu_geri)
        row2 = BoxLayout(spacing=10, size_hint_y=0.25)
        btn_excel_yedek = Button(text='Excel Yedek Al'); make_rounded(btn_excel_yedek, color=(1, 0.2, 1, 1))
        btn_excel_yedek.bind(on_press=self.xlsx_yedek_al)
        btn_excel_geri = Button(text='Excel Geri Yükle'); make_rounded(btn_excel_geri, color=(1, 0.2, 1, 1))
        btn_excel_geri.bind(on_press=self.xlsx_geri_yukle)
        row2.add_widget(btn_excel_yedek); row2.add_widget(btn_excel_geri)
        layout_excel.add_widget(row1); layout_excel.add_widget(row2); layout_excel.add_widget(self.excel_durum)
        excel_tab.add_widget(layout_excel)
        ayar_tab = TabbedPanelItem(text='Ayar')
        layout_ayar = BoxLayout(orientation='vertical', padding=5, spacing=5)
        layout_ayar.add_widget(Label(text='Yedek Klasörü:', bold=True, color=(0.9,0.6, 0.3, 1)))
        self.klasor_label = Label(text=self.data_manager.data['ayarlar'].get('backup_dir', 'backups'), size_hint_y=1, halign='center')
        btn_klasor_sec = Button(text='Klasör Seç', size_hint_y=0.5); make_rounded(btn_klasor_sec, color=(0.3, 0.6, 0.9, 1))
        btn_klasor_sec.bind(on_press=self.klasor_sec)
        layout_ayar.add_widget(self.klasor_label); layout_ayar.add_widget(btn_klasor_sec)
        self.otomatik_check = CheckBox(active=self.data_manager.data['ayarlar'].get('otomatik_yedek', True), size_hint_y=0.4)
        layout_ayar.add_widget(Label(text='Otomatik Yedek:')); layout_ayar.add_widget(self.otomatik_check)
        self.siklik_input = TextInput(text=str(self.data_manager.data['ayarlar'].get('yedek_sikligi', 7)), input_filter='int', size_hint_y=0.5, halign='center')
        layout_ayar.add_widget(Label(text='Yedek Sıklığı (Gün):')); layout_ayar.add_widget(self.siklik_input)
        btn_kaydet = Button(text='Ayarları Kaydet', size_hint_y=0.5); make_rounded(btn_kaydet, color=(0.6,1,1,1))
        btn_kaydet.bind(on_press=self.ayar_kaydet); layout_ayar.add_widget(btn_kaydet)
        ayar_tab.add_widget(layout_ayar); tab_panel.add_widget(json_tab); tab_panel.add_widget(excel_tab); tab_panel.add_widget(ayar_tab)
        self.content = tab_panel

    def klasor_sec(self, instance):
        def on_folder_selected(path): self.klasor_label.text = path
        popup = KlasorSecimPopup(callback=on_folder_selected); popup.open()

    def ayar_kaydet(self, instance):
        self.data_manager.data['ayarlar']['backup_dir'] = self.klasor_label.text
        self.data_manager.data['ayarlar']['otomatik_yedek'] = self.otomatik_check.active
        try: self.data_manager.data['ayarlar']['yedek_sikligi'] = int(self.siklik_input.text)
        except: pass
        self.data_manager.save_data(); self.json_durum.text = "Ayarlar kaydedildi."

    def json_yedek_al(self, instance):
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_file = os.path.join(self.data_manager.backup_dir, f'ZDtakip_backup_{timestamp}.json')
        if self.data_manager.yedek_al(backup_file): self.json_durum.text = f"Yedek alındı: {os.path.basename(backup_file)}"

    def json_geri_yukle(self, instance):
        def dosya_secildi(path):
            if self.data_manager.yedekten_geri_yukle(path):
                self.json_durum.text = "Geri yüklendi."; App.get_running_app().root.ogrenci_listesi_guncelle()
        popup = DosyaSecimPopup(file_type='json', callback=dosya_secildi); popup.open()

    def xlsx_yedek_al(self, instance):
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_file = os.path.join(self.data_manager.backup_dir, f'ZDtakip_backup_{timestamp}.xlsx')
        if self.data_manager.excel_yedek_al(backup_file): self.excel_durum.text = "Excel yedeği alındı."

    def xlsx_konu_yedek_al(self, instance):
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_file = os.path.join(self.data_manager.backup_dir, f'konular_backup_{timestamp}.xlsx')
        if self.data_manager.excel_konu_yedek_al(backup_file): self.excel_durum.text = "Konu yedeği alındı."

    def xlsx_geri_yukle(self, instance):
        def dosya_secildi(path):
            success, msg = self.data_manager.excelden_yukle(path)
            self.excel_durum.text = msg
            if success: App.get_running_app().root.ogrenci_listesi_guncelle()
        popup = DosyaSecimPopup(file_type='excel', callback=dosya_secildi); popup.open()

class KisiYonetPopup(BeyazPopup):
    def __init__(self, data_manager, ana_ekran=None, **kwargs):
        super().__init__(**kwargs)
        self.data_manager = data_manager; self.ana_ekran = ana_ekran; self.title = 'Kişi Yönetimi'; self.size_hint = (1,1)
        layout = BoxLayout(orientation='vertical', spacing=10)
        
        # Üst Bilgi Paneli (Öğrenci Sayısı)
        info_layout = BoxLayout(size_hint_y=0.05, padding=[10, 0])
        self.toplam_label = Label(text=f"Toplam Öğrenci: {len(self.data_manager.data['ogrenciler'])}", color=(0,0,0,1), bold=True, halign='left')
        self.toplam_label.bind(size=self.toplam_label.setter('text_size'))
        info_layout.add_widget(self.toplam_label)
        layout.add_widget(info_layout)
        
        search_layout = BoxLayout(size_hint_y=0.06, spacing=10)
        self.search_input = TextInput(hint_text='Öğrenci Ara', size_hint_x=0.5, halign='center', multiline=False)
        self.search_input.bind(text=self.filter_ogrenciler)
        btn_ekle = Button(text='Yeni Ekle', size_hint_x=0.25); make_rounded(btn_ekle, color=(0.2, 0.8, 0.2, 1))
        btn_ekle.bind(on_press=self.yeni_ogrenci_ekle)
        btn_sirala = Button(text='<--->', size_hint_x=0.25); make_rounded(btn_sirala, color=(0.2, 0.2, 0.6, 1))
        btn_sirala.bind(on_press=self.toggle_siralama)
        search_layout.add_widget(self.search_input); search_layout.add_widget(btn_ekle); search_layout.add_widget(btn_sirala)
        layout.add_widget(search_layout)
        scroll = ScrollView(); self.ogrenci_container = GridLayout(cols=1, spacing=5, size_hint_y=None, padding=10)
        self.ogrenci_container.bind(minimum_height=self.ogrenci_container.setter('height'))
        scroll.add_widget(self.ogrenci_container); layout.add_widget(scroll)
        self.reverse_order = False; self.content = layout; self.filter_ogrenciler()

    def filter_ogrenciler(self, *args):
        self.ogrenci_container.clear_widgets(); search_text = self.search_input.text.lower()
        ogr_list = sorted(self.data_manager.data['ogrenciler'].items(), key=lambda x: sinif_grup_key(x[1]))
        if getattr(self, 'reverse_order', False): ogr_list = list(reversed(ogr_list))
        
        # Filtrelenmiş listeyi oluştururken sayıyı da güncelleyelim
        filtered_count = 0
        for oid, o in ogr_list:
            if search_text in f"{o.get('ad','')} {o.get('soyad','')}".lower():
                filtered_count += 1
                sinif_grup = f"{o.get('ozel_grup') or o.get('sinif')} {o.get('grup')}"
                btn = Button(text=f"{o['ad']} {o['soyad']} {sinif_grup}", size_hint_y=None, height=dp(60)); make_rounded(btn, color=(0.95,0.95,0.95,1))
                btn.ogrenci_id = oid; btn.color = (0,0,0,1); btn.bind(on_press=self.ogrenci_duzenle); self.ogrenci_container.add_widget(btn)
        
        # Etiketi güncelle
        total = len(self.data_manager.data['ogrenciler'])
        if search_text:
            self.toplam_label.text = f"Toplam: {total} | Bulunan: {filtered_count}"
        else:
            self.toplam_label.text = f"Toplam Öğrenci: {total}"

    def toggle_siralama(self, instance): self.reverse_order = not self.reverse_order; self.filter_ogrenciler()
    def yeni_ogrenci_ekle(self, instance):
        popup = OgrenciDuzenlePopup(data_manager=self.data_manager, ana_ekran=self.ana_ekran); popup.bind(on_dismiss=self.filter_ogrenciler); popup.open()
    def ogrenci_duzenle(self, instance):
        popup = OgrenciDuzenlePopup(data_manager=self.data_manager, ogrenci_id=instance.ogrenci_id, ana_ekran=self.ana_ekran); popup.bind(on_dismiss=self.filter_ogrenciler); popup.open()

class KonuYonetPopup(BeyazPopup):
    def __init__(self, data_manager, **kwargs):
        super().__init__(**kwargs)
        self.data_manager = data_manager; self.title = 'Konu Yönetimi'; self.size_hint = (1,1)
        layout = BoxLayout(orientation='vertical', spacing=10)
        yeni_layout = BoxLayout(size_hint_y=0.06, spacing=10)
        self.yeni_input = TextInput(hint_text='Konu adı', size_hint_x=0.6, halign='center')
        self.sira_input = TextInput(hint_text='Sıra', size_hint_x=0.2, input_filter='int', halign='center')
        btn_ekle = Button(text='Ekle', size_hint_x=0.2); make_rounded(btn_ekle, color=(0.2, 0.6, 1, 1))
        btn_ekle.bind(on_press=self.konu_ekle)
        yeni_layout.add_widget(self.yeni_input); yeni_layout.add_widget(self.sira_input); yeni_layout.add_widget(btn_ekle)
        layout.add_widget(yeni_layout)
        self.sinif_spinner = Spinner(text='5', values=['5', '6', '7', '8', '9', '10', '11', '12', 'M1', 'M2', 'M3', 'M4', 'MT', 'G1', 'G2', 'G3', 'GT'], size_hint_y=0.06); make_rounded(self.sinif_spinner, color=(0.9, 0.6, 0.3, 1))
        self.sinif_spinner.bind(text=self.konu_listesi_guncelle); layout.add_widget(self.sinif_spinner)
        scroll = ScrollView(); self.konu_container = GridLayout(cols=1, spacing=5, size_hint_y=None, padding=10)
        self.konu_container.bind(minimum_height=self.konu_container.setter('height'))
        scroll.add_widget(self.konu_container); layout.add_widget(scroll)
        self.reverse_order = False; self.content = layout; self.konu_listesi_guncelle()

    def konu_listesi_guncelle(self, *args):
        self.konu_container.clear_widgets(); sinif = self.sinif_spinner.text
        konular = list(self.data_manager.data['konular'].get(sinif, []))
        if getattr(self, 'reverse_order', False): konular = list(reversed(konular))
        for idx, k in enumerate(konular):
            btn = Button(text=f"{idx+1}. {k['baslik']}", size_hint_y=None, height=dp(50), color=(0,0,0,1)); make_rounded(btn, color=(0.95,0.95,0.95,1))
            btn.konu_idx = idx; btn.bind(on_press=self.konu_duzenle); self.konu_container.add_widget(btn)

    def konu_ekle(self, instance):
        baslik = self.yeni_input.text.strip(); sinif = self.sinif_spinner.text
        if not baslik: return
        if sinif not in self.data_manager.data['konular']: self.data_manager.data['konular'][sinif] = []
        konular = self.data_manager.data['konular'][sinif]
        yid = max([k['id'] for k in konular], default=0) + 1
        try:
            sira = int(self.sira_input.text)
            konular.insert(sira-1, {'id': yid, 'baslik': baslik})
        except: konular.append({'id': yid, 'baslik': baslik})
        self.data_manager.save_data(); self.yeni_input.text = ''; self.konu_listesi_guncelle()

    def konu_duzenle(self, instance):
        idx = instance.konu_idx; sinif = self.sinif_spinner.text; k = self.data_manager.data['konular'][sinif][idx]
        content = BoxLayout(orientation='vertical', spacing=10, padding=10)
        ti = TextInput(text=k['baslik'], multiline=False)
        btns = BoxLayout(size_hint_y=None, height=dp(50), spacing=10)
        b1 = Button(text='İptal'); b2 = Button(text='Sil'); b3 = Button(text='Kaydet')
        btns.add_widget(b1); btns.add_widget(b2); btns.add_widget(b3); content.add_widget(ti); content.add_widget(btns)
        p = BeyazPopup(title='Konu Düzenle', content=content, size_hint=(0.8,0.4))
        def save(x): k['baslik'] = ti.text.strip(); self.data_manager.save_data(); self.konu_listesi_guncelle(); p.dismiss()
        def delete(x): del self.data_manager.data['konular'][sinif][idx]; self.data_manager.save_data(); self.konu_listesi_guncelle(); p.dismiss()
        b1.bind(on_press=lambda x: p.dismiss()); b2.bind(on_press=delete); b3.bind(on_press=save); p.open()

class OgrenciDuzenlePopup(BeyazPopup):
    def __init__(self, data_manager, ogrenci_id=None, ana_ekran=None, **kwargs):
        super().__init__(**kwargs)
        self.data_manager = data_manager; self.ogrenci_id = ogrenci_id; self.ana_ekran = ana_ekran
        if ogrenci_id: self.yukle_ogrenci()
    def yukle_ogrenci(self):
        o = self.data_manager.data['ogrenciler'][self.ogrenci_id]
        self.ids.ad_input.text = o.get('ad',''); self.ids.soyad_input.text = o.get('soyad','')
        self.ids.sinif_spinner.text = o.get('ozel_grup') or str(o.get('sinif','5'))
        self.ids.grup_spinner.text = str(o.get('grup','1'))
        container = self.ids.konular_container; container.clear_widgets()
        sinif = o.get('ozel_grup') or str(o.get('sinif','5'))
        for k in self.data_manager.data['konular'].get(sinif, []):
            row = BoxLayout(size_hint_y=None, height=dp(40)); chk = CheckBox(size_hint_x=0.2); chk.konu_id = k['id']
            chk.active = str(k['id']) in o.get('islenen_konular', [])
            row.add_widget(chk); row.add_widget(Label(text=k['baslik'], color=(0,0,0,1))); container.add_widget(row)
    def kaydet(self):
        ad = self.ids.ad_input.text.strip(); soyad = self.ids.soyad_input.text.strip()
        if not ad: return
        sinif_ozel = self.ids.sinif_spinner.text
        grup = self.ids.grup_spinner.text
        islenen = [str(c.konu_id) for c in self.ids.konular_container.walk() if isinstance(c, CheckBox) and c.active]
        if not self.ogrenci_id: self.ogrenci_id = self.data_manager.get_next_ogrenci_id()
        self.data_manager.data['ogrenciler'][self.ogrenci_id] = {
            'ad': ad, 'soyad': soyad, 'sinif': sinif_ozel if sinif_ozel.isdigit() else '5',
            'ozel_grup': '' if sinif_ozel.isdigit() else sinif_ozel,
            'grup': grup, 'islenen_konular': islenen
        }
        self.data_manager.save_data()
        if self.ana_ekran: self.ana_ekran.ogrenci_listesi_guncelle()
        self.dismiss()
    def sil_onay(self):
        if not self.ogrenci_id: return
        content = BoxLayout(orientation='vertical', padding=10, spacing=10)
        content.add_widget(Label(text='Bu öğrenciyi silmek istediğinize emin misiniz?', color=(0,0,0,1)))
        btns = BoxLayout(size_hint_y=None, height=dp(50), spacing=10)
        b1 = Button(text='İptal'); b2 = Button(text='Sil')
        btns.add_widget(b1); btns.add_widget(b2); content.add_widget(btns)
        p = BeyazPopup(title='Silme Onayı', content=content, size_hint=(0.8, 0.3))
        def sil(x):
            del self.data_manager.data['ogrenciler'][self.ogrenci_id]
            self.data_manager.save_data()
            if self.ana_ekran: self.ana_ekran.ogrenci_listesi_guncelle()
            p.dismiss(); self.dismiss()
        b1.bind(on_press=lambda x: p.dismiss()); b2.bind(on_press=sil); p.open()

class AnaEkran(BoxLayout):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.data_manager = DataManager()
        self.secili_ogrenciler = set()
        self._ex_press_time = [None]
        self._ex_long_fired = [False]
        Clock.schedule_once(lambda dt: self.ogrenci_listesi_guncelle())

    def ex_kisa_basma(self):
        """EX butonuna basıldığında timer başlat"""
        self._ex_long_fired[0] = False
        self._ex_press_time[0] = Clock.schedule_once(self._ex_uzun_basma_callback, 1.0)

    def ex_uzun_basma(self):
        """EX butonu bırakıldığında - kısa basma ise timer iptal et ve kapat"""
        if self._ex_press_time[0] is not None:
            self._ex_press_time[0].cancel()
            self._ex_press_time[0] = None
        if not self._ex_long_fired[0]:
            # Kısa basma: programı kapat
            App.get_running_app().stop()

    def _ex_uzun_basma_callback(self, dt):
        """1 saniye geçtiyse uzun basma olarak ZDmenu.py çalıştır"""
        self._ex_long_fired[0] = True
        self._ex_press_time[0] = None
        try:
            os.chdir('/storage/emulated/0/ZDdrive/ZDMenu/')
            root = App.get_running_app().root
            if root:
                root.clear_widgets()
            new_globals = {'__name__': '__main__', '__file__': '/storage/emulated/0/ZDdrive/ZDMenu/ZDmenu.py'}
            new_globals.update(globals())
            with open('/storage/emulated/0/ZDdrive/ZDMenu/ZDmenu.py', 'r', encoding='utf-8') as f:
                exec(f.read(), new_globals)
        except Exception as e:
            popup = Popup(title='Hata', content=Label(text=f"ZDmenu.py çalıştırılamadı:\n{str(e)}"), size_hint=(0.8, 0.4))
            popup.open()

    def ogrenci_listesi_guncelle(self, *args):
        self.ids.ogrenci_listesi.clear_widgets()
        search_text = self.ids.ogrenci_ara.text.lower()
        sinif_filter = self.ids.sinif_spinner.text
        grup_filter = self.ids.grup_spinner.text
        
        ogr_list = sorted(self.data_manager.data['ogrenciler'].items(), key=lambda x: sinif_grup_key(x[1]))
        
        for oid, o in ogr_list:
            if search_text and search_text not in f"{o.get('ad','')} {o.get('soyad','')}".lower(): continue
            if sinif_filter != 'Tümü':
                o_sinif = o.get('ozel_grup') or o.get('sinif')
                if o_sinif != sinif_filter: continue
            if grup_filter != 'Tümü' and o.get('grup') != grup_filter: continue
            
            row = BoxLayout(size_hint_y=None, height=dp(50), spacing=10)
            chk = CheckBox(size_hint_x=0.1, active=(oid in self.secili_ogrenciler))
            chk.ogrenci_id = oid
            chk.bind(active=self.on_checkbox_active)
            
            btn_text = f"{o['ad']} {o['soyad']} ({o.get('ozel_grup') or o.get('sinif')}-{o.get('grup')})"
            btn = Button(text=btn_text, size_hint_x=0.9, color=(0,0,0,1))
            make_rounded(btn, color=(0.95, 0.95, 0.95, 1))
            btn.ogrenci_id = oid
            btn.bind(on_press=lambda x: self.ogrenci_detay_popup(x.ogrenci_id))
            
            row.add_widget(chk); row.add_widget(btn)
            self.ids.ogrenci_listesi.add_widget(row)

    def on_checkbox_active(self, checkbox, value):
        if value: self.secili_ogrenciler.add(checkbox.ogrenci_id)
        else: self.secili_ogrenciler.discard(checkbox.ogrenci_id)
        self.ids.secili_sayisi.text = f"Seçili: {len(self.secili_ogrenciler)}"

    def tumunu_sec(self):
        for child in self.ids.ogrenci_listesi.children:
            for widget in child.children:
                if isinstance(widget, CheckBox): widget.active = True
    
    def secimi_temizle(self):
        for child in self.ids.ogrenci_listesi.children:
            for widget in child.children:
                if isinstance(widget, CheckBox): widget.active = False
        self.secili_ogrenciler.clear()
        self.ids.secili_sayisi.text = "Seçili: 0"

    def kisi_yonet_popup(self):
        KisiYonetPopup(data_manager=self.data_manager, ana_ekran=self).open()

    def konu_yonet_popup(self):
        KonuYonetPopup(data_manager=self.data_manager).open()

    def yedek_popup(self):
        YedekPopup(data_manager=self.data_manager).open()

    def ogrenci_detay_popup(self, oid):
        popup = OgrenciDuzenlePopup(data_manager=self.data_manager, ogrenci_id=oid, ana_ekran=self)
        popup.open()

    def konu_ata(self):
        if not self.secili_ogrenciler: return
        content = BoxLayout(orientation='vertical', spacing=10, padding=10)
        secili_ogrenciler = [
            self.data_manager.data['ogrenciler'][oid]
            for oid in self.secili_ogrenciler
            if oid in self.data_manager.data['ogrenciler']
        ]
        if not secili_ogrenciler:
            return

        # Ekran, seçilen öğrencilerin gerçek sınıf/özel grup bilgisiyle açılır.
        secili_siniflar = list(dict.fromkeys(
            str(o.get('ozel_grup') or o.get('sinif', '5'))
            for o in secili_ogrenciler
        ))
        ilk_sinif = secili_siniflar[0]
        sinif_spinner = Spinner(
            text=ilk_sinif,
            values=secili_siniflar,
            size_hint_y=None,
            height=dp(50),
            # Tek sınıf seçilse bile alanı disabled yapmıyoruz; Kivy disabled
            # durumunda yazıyı soluklaştırdığı için sınıf adı zor okunuyor.
            color=(1, 1, 1, 1),
            background_color=(0.2, 0.6, 1, 1),
            bold=True
        )
        konu_scroll = ScrollView(); konu_listesi = GridLayout(cols=1, spacing=5, size_hint_y=None); konu_listesi.bind(minimum_height=konu_listesi.setter('height'))
        konu_scroll.add_widget(konu_listesi)
        
        def konulari_yukle(spinner, text):
            konu_listesi.clear_widgets()
            # Seçilen öğrencilerin ilgili sınıfta ortak olarak işaretlediği
            # konular işaretli açılır.
            secili_konular = [
                {str(konu_id) for konu_id in o.get('islenen_konular', [])}
                for o in secili_ogrenciler
                if str(o.get('ozel_grup') or o.get('sinif', '5')) == text
            ]
            ortak_islenenler = set.intersection(*secili_konular) if secili_konular else set()
            for k in self.data_manager.data['konular'].get(text, []):
                row = BoxLayout(size_hint_y=None, height=dp(40)); c = CheckBox(size_hint_x=0.2)
                c.konu_id = k['id']; c.active = str(k['id']) in ortak_islenenler
                row.add_widget(c); row.add_widget(Label(text=k['baslik'], color=(0,0,0,1))); konu_listesi.add_widget(row)
        
        sinif_spinner.bind(text=konulari_yukle); konulari_yukle(None, ilk_sinif)
        content.add_widget(sinif_spinner); content.add_widget(konu_scroll)
        btns = BoxLayout(size_hint_y=None, height=dp(50), spacing=10)
        b1 = Button(text='İptal'); b2 = Button(text='Ata')
        btns.add_widget(b1); btns.add_widget(b2); content.add_widget(btns)
        p = BeyazPopup(title='Konu Ata', content=content, size_hint=(0.9, 0.8))
        
        def ata(x):
            secili_konular = [str(c.konu_id) for c in konu_listesi.walk() if isinstance(c, CheckBox) and c.active]
            for oid in self.secili_ogrenciler:
                o = self.data_manager.data['ogrenciler'][oid]
                # Birden fazla sınıf seçilmişse yalnızca ekranda gösterilen
                # sınıfa ait öğrencileri güncelle.
                ogrenci_sinifi = str(o.get('ozel_grup') or o.get('sinif', '5'))
                if ogrenci_sinifi != sinif_spinner.text:
                    continue
                mevcut = set(o.get('islenen_konular', []))
                mevcut.update(secili_konular)
                o['islenen_konular'] = list(mevcut)
            self.data_manager.save_data(); p.dismiss(); self.secimi_temizle(); self.ogrenci_listesi_guncelle()
        
        b1.bind(on_press=lambda x: p.dismiss()); b2.bind(on_press=ata); p.open()

class ZDTakipApp(App):
    def build(self):
        Window.clearcolor = (0.98, 0.98, 0.96, 1)
        return AnaEkran()

if __name__ == '__main__':
    ZDTakipApp().run()
