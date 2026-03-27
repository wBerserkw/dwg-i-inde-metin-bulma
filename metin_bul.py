import sys
import win32com.client
import pythoncom
from win32com.client import VARIANT # Koordinat düzeltmesi için gerekli
from PyQt5.QtWidgets import (QApplication, QWidget, QVBoxLayout, QLineEdit, 
                             QListWidget, QPushButton, QLabel, QMessageBox)
from PyQt5.QtCore import Qt

class AutoCADPratikBulucu(QWidget):
    def __init__(self):
        super().__init__()
        try:
            # COM Bağlantısını başlat
            pythoncom.CoInitialize()
            self.acad = win32com.client.Dispatch("AutoCAD.Application")
            self.doc = self.acad.ActiveDocument
            
            self.found_items = []            # Tüm veriler
            self.current_visible_items = []  # Filtrelenmiş veriler
            
            self.init_ui()
        except Exception as e:
            print(f"Bağlantı Hatası: {e}")

    def init_ui(self):
        self.setWindowTitle('AutoCAD Pratik Text Bulucu')
        self.setFixedWidth(350)
        self.setFixedHeight(550)
        self.setWindowFlags(Qt.WindowStaysOnTopHint) # Hep üstte kalır

        layout = QVBoxLayout()

        # 1. Buton: Seçim
        self.btn_select = QPushButton('1. EKRANDAN ALAN SEÇ\n(Seçince Enter\'a Basın)')
        self.btn_select.setStyleSheet("height: 60px; background-color: #2c3e50; color: white; font-weight: bold; border-radius: 5px;")
        self.btn_select.clicked.connect(self.run_selection)
        layout.addWidget(self.btn_select)

        # 2. Arama Kutusu
        layout.addWidget(QLabel('2. Metin Ara (Filtrele):'))
        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText("Aranacak kelimeyi yazın...")
        self.search_input.textChanged.connect(self.filter_results)
        layout.addWidget(self.search_input)

        # 3. Liste
        self.list_widget = QListWidget()
        self.list_widget.itemDoubleClicked.connect(self.go_to_element) # Çift tıklama tespiti
        layout.addWidget(self.list_widget)

        # 4. Durum Çubuğu
        self.status = QLabel('Durum: Bekleniyor...')
        self.status.setWordWrap(True)
        layout.addWidget(self.status)

        self.setLayout(layout)

    def run_selection(self):
        self.setEnabled(False)
        self.status.setText("AutoCAD'de alanı seçin ve ENTER'a basın...")
        QApplication.processEvents()

        try:
            try: self.doc.SelectionSets.Item("SEARCH_SS").Delete()
            except: pass
            
            ss = self.doc.SelectionSets.Add("SEARCH_SS")
            ss.SelectOnScreen()

            self.found_items = []
            for i in range(ss.Count):
                obj = ss.Item(i)
                if obj.ObjectName in ["AcDbText", "AcDbMText"]:
                    self.found_items.append({'text': obj.TextString, 'obj': obj})

            self.status.setText(f"Tamam: {len(self.found_items)} metin bulundu.")
            self.filter_results()

        except Exception as e:
            self.status.setText("Seçim iptal edildi.")
        finally:
            self.setEnabled(True)
            self.activateWindow()

    def filter_results(self):
        query = self.search_input.text().lower()
        self.list_widget.clear()
        self.current_visible_items = []
        
        for item in self.found_items:
            if query in item['text'].lower():
                self.list_widget.addItem(item['text'])
                self.current_visible_items.append(item)

    # --- BURASI KRİTİK: go_to_element ARTIK CLASS İÇİNDE ---
    def go_to_element(self, list_item):
        try:
            # Tıklanan satırın indeksini al
            index = self.list_widget.row(list_item)
            target_data = self.current_visible_items[index]
            obj = target_data['obj']
            
            # Koordinatları al
            point = obj.InsertionPoint
            
            # Koordinatı AutoCAD'in kabul edeceği VARIANT formatına çevir
            acad_point = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (point[0], point[1], point[2]))
            
            # AutoCAD'e Odaklan
            self.acad.ZoomCenter(acad_point, 100.0)
            
            # Nesneyi güncelle/parlat
            obj.Update()
            self.status.setText(f"Gidildi: {target_data['text'][:20]}...")
            
        except Exception as e:
            self.status.setText(f"Koordinata gitme hatası: {e}")

if __name__ == '__main__':
    app = QApplication(sys.argv)
    app.setStyle('Fusion')
    window = AutoCADPratikBulucu()
    window.show()
    sys.exit(app.exec_())