import customtkinter as ctk
import tkinter as tk
from tkinter import messagebox
import gspread
from google.oauth2.service_account import Credentials
import datetime
import json
import tempfile
import os
import re

class EtsyProfitCalculatorAdvanced:
    def __init__(self):
        # CustomTkinter tema ayarları - Mor/Siyah tema
        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")
        
        # Ana pencere
        self.root = ctk.CTk()
        self.root.title("Etsy Sipariş Yönetim & Kar Hesaplama Sistemi")
        self.root.geometry("1100x900")
        self.root.configure(fg_color=("#1a1a2e", "#16213e"))
        
        # Google Sheets bağlantısı
        self.gc = None
        self.worksheet = None
        
        # Sabit Spreadsheet ID
        self.SPREADSHEET_ID = "14gtauDEdj68jrv2n1ZaqVO1-ZkzwOLakWh3CRDL0Tcs"
        
        # Gömülü credentials
        self.embedded_credentials = {
            "type": "service_account",
            "project_id": "strange-vine-419717",
            "private_key_id": "476823894b1d507a554d48653897c37282635fe5",
            "private_key": "-----BEGIN PRIVATE KEY-----\nMIIEvQIBADANBgkqhkiG9w0BAQEFAASCBKcwggSjAgEAAoIBAQCwwtky4wJMBKnz\nkgPzG8C2GxioLJVwgBGwmhq8FQG88FgwGL+Q0UYDTyYB70+PXQIV8T32VDEQP95l\nfSLvgFbEneP8mU2U8bkhnDxJOgwe+7CtBgVO4ZnUcnJA3sRq2RgO6HHR1lIWRQwM\nCS7+TL9SfZr0nSnrFuQL/3CPdCsLDbSjMZFa4yopiXQfunYdZd0ErNU13xc162ex\nuFmUufZjQVQ3ThGwQ8zMPTr2tddkXPghyJfFMNxGWP5pxLS9BAKvJ3AdmEVOpF2g\nAV9WkneH+BXtd8S/zekE9WkbvMr9KuwZHrA8JU/dmOuIMNM02FPKajht+rNVyJzN\nHR0RlPqzAgMBAAECggEAQeJGidCSXRpJ7HcK0NUR1e6wmJKRmu6paU1vVJZx4OYm\nwLqgwI44Teh07rivy2xr6BjUsxl7diaQMvzbBjEsZjnBrjfH8pHMoun0kIi51tyS\nZFN/rACr0UNdMa+2v2qurHPYZNHBI/rVfDD6GqApmcomdTGVW8Ja+tvZrSasGoCB\nJeY8O/IYd/NfcFJKpfk7tndC8bYOSfhHFsaHi3/wBoWh5OGxTLM17fMSZMZCRiCz\nqzH4csdiICjt2Z4aK+1mwwB/zPN9wBOLz0XE5MFHeW9elJyoHeO6Zow+o5p7QCP8\n+HB/wYRu92qQhtIiGSxiM6KGwhds1FgvLpqM/jRYVQKBgQDasxbm/uObh7gTwJJo\nSN4v0xYes7FIZoScunyFey9K1q6ougiR0uP+Vb+YtTa9zp0cbDUf3uGwyFd5vX1l\nT+OVXhlzBDiND9sjMB02Evjlg7IzLofSGwR3xjh9SDEikk/7GMyI1kY4E20TkZcK\nFSmqbRF3NIXG78QkdAnxgk2KpQKBgQDO6KIWJkDf5hILXdAHFAuTZSaKkPH7mfPv\nzr+NrIYUYYJNDymcPY3kEifB1WuDKAYxDIbuyuPfGmSd8JJpfrTCQ2F5byuogkN7\n2ubQ7Y6t5CdIs11qCAIBTNZX/Jgq0utHT1sozqy0jmdOxAMa7BAx5ywC9tVgejD5\nHioWwRTodwKBgQDIGizOVlFzMQ7gI8bR3DpPj9ghZ1DCaerUbF0a1MdEtoFAqFbG\n9irdvx97XfMkYDOomelRq+Dcm7JOFW7yj9IwDNVEQ4xqpSNgYtmXbGyHs6QM6Hol\nZ8sCvD9bgf5TH4RGvz4FxeihzkRzLzb/ZrWk1f6xD0GH8EGLCRFABHVmcQKBgGfp\n6c2Z9Kb+Ez3mJZ4IcS/bcxnQZddooFxlx0pNxSDjP9+Xp9wyBdrvS0xL9Szvovxr\nQDEZcIwR40p3EfEtk3alBIVKUfDVSzMe4yE2zZuDpD8c5eNkli00+8lAsOOA/mzX\n6/54ncAobLXgN3cD67ZEVZQ/hzZm58WVYqn+2pNNAoGALNn0NbvhIcHsR7/nn7IP\nM6E43YoxJFylHgrJUqCJrzewmJh4tkAAWizTxA4o7j18h94Shlo/cOxuZXwCchtB\nk8r4kNtqL2CV0UeU0UmhCL7bq/VOHW4zBTdjiRjHDfrJgCJq21Rs98v2NVGu3bNq\nIVrh6jJ7YbvdKpqmx9WCvsg=\n-----END PRIVATE KEY-----\n",
            "client_email": "etsy-calculator@strange-vine-419717.iam.gserviceaccount.com",
            "client_id": "115714535308540846578",
            "auth_uri": "https://accounts.google.com/o/oauth2/auth",
            "token_uri": "https://oauth2.googleapis.com/token",
            "auth_provider_x509_cert_url": "https://www.googleapis.com/oauth2/v1/certs",
            "client_x509_cert_url": "https://www.googleapis.com/robot/v1/metadata/x509/etsy-calculator%40strange-vine-419717.iam.gserviceaccount.com",
            "universe_domain": "googleapis.com"
        }
        
        # Pencereyi ortalama
        self.center_window()
        
        # Scrollable frame oluştur
        self.main_frame = ctk.CTkScrollableFrame(
            self.root,
            width=1050,
            height=850,
            fg_color=("#0f0f23", "#0f0f23"),
            corner_radius=20
        )
        self.main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Başlık
        self.create_header()
        
        # Google Sheets bağlantı bölümü
        self.create_sheets_connection_section()
        
        # Sipariş bilgileri bölümü
        self.create_order_info_section()
        
        # Ayarlar bölümü
        self.create_settings_section()
        
        # Gelir bölümü  
        self.create_income_section()
        
        # Maliyet bölümü
        self.create_cost_section()
        
        # Hesapla ve Kaydet butonu
        self.create_calculate_and_save_button()
        
        # Sonuç bölümü
        self.create_result_section()
        
        # Otomatik bağlantı kur
        self.auto_connect_to_sheets()
        
    def center_window(self):
        self.root.update_idletasks()
        width = 1100
        height = 900
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f"{width}x{height}+{x}+{y}")
    
    def create_header(self):
        header_frame = ctk.CTkFrame(
            self.main_frame,
            height=110,
            fg_color=("#6a0dad", "#8a2be2"),
            corner_radius=20
        )
        header_frame.pack(fill="x", padx=20, pady=(20, 30))
        header_frame.pack_propagate(False)
        
        title_label = ctk.CTkLabel(
            header_frame,
            text="🚀 ETSY SİPARİŞ YÖNETİM SİSTEMİ 🚀\n💎 Bayaffluence 💎",
            font=ctk.CTkFont(size=24, weight="bold", family="Helvetica"),
            text_color="white"
        )
        title_label.pack(expand=True)
    
    def create_section_frame(self, title, color):
        section_frame = ctk.CTkFrame(
            self.main_frame,
            fg_color=color,
            corner_radius=20
        )
        section_frame.pack(fill="x", padx=20, pady=15)
        
        title_label = ctk.CTkLabel(
            section_frame,
            text=title,
            font=ctk.CTkFont(size=20, weight="bold", family="Helvetica"),
            text_color="white"
        )
        title_label.pack(pady=(20, 15))
        
        return section_frame
    
    def create_input_row(self, parent, label_text, var_name, input_type="entry", options=None, width=150):
        row_frame = ctk.CTkFrame(parent, fg_color="transparent")
        row_frame.pack(fill="x", padx=25, pady=10)
        
        label = ctk.CTkLabel(
            row_frame,
            text=label_text,
            font=ctk.CTkFont(size=16, weight="bold", family="Helvetica"),
            text_color="white",
            width=280,
            anchor="w"
        )
        label.pack(side="left", padx=(0, 20))
        
        if input_type == "entry":
            widget = ctk.CTkEntry(
                row_frame,
                width=width,
                placeholder_text="Bilgi girin...",
                font=ctk.CTkFont(size=15, family="Helvetica"),
                fg_color=("#2a2a2a", "#3a3a3a"),
                border_color=("#6a0dad", "#8a2be2"),
                border_width=2,
                corner_radius=10
            )
            setattr(self, var_name, widget)
        elif input_type == "combobox":
            widget = ctk.CTkComboBox(
                row_frame,
                values=options,
                width=width,
                font=ctk.CTkFont(size=15, family="Helvetica"),
                fg_color=("#2a2a2a", "#3a3a3a"),
                border_color=("#6a0dad", "#8a2be2"),
                button_color=("#6a0dad", "#8a2be2"),
                corner_radius=10
            )
            setattr(self, var_name, widget)
        elif input_type == "radio":
            radio_frame = ctk.CTkFrame(row_frame, fg_color="transparent")
            radio_frame.pack(side="right")
            
            radio_var = tk.StringVar(value=options[0][1])
            setattr(self, var_name, radio_var)
            
            for text, value in options:
                radio = ctk.CTkRadioButton(
                    radio_frame,
                    text=text,
                    variable=radio_var,
                    value=value,
                    font=ctk.CTkFont(size=14, family="Helvetica"),
                    fg_color=("#6a0dad", "#8a2be2"),
                    border_color=("#6a0dad", "#8a2be2"),
                    text_color="white"
                )
                radio.pack(side="left", padx=15)
            
            return radio_frame
        
        widget.pack(side="right", padx=(0, 25))
        return widget
    
    def create_sheets_connection_section(self):
        sheets_frame = self.create_section_frame("🔗 GOOGLE SHEETS BAĞLANTISI", ("#4a154b", "#6a0dad"))
        
        # Bağlantı durumu (Spreadsheet ID gizli)
        self.connection_status = ctk.CTkLabel(
            sheets_frame,
            text="🔴 Bağlantı bekleniyor...",
            font=ctk.CTkFont(size=16, weight="bold", family="Helvetica"),
            text_color=("#ff6b6b", "#ff6b6b")
        )
        self.connection_status.pack(pady=(10, 25))
    
    def create_order_info_section(self):
        order_frame = self.create_section_frame("📦 SİPARİŞ BİLGİLERİ", ("#2d1b69", "#4c2c85"))
        
        # İlk satır: Sipariş numarası, tarih, müşteri adı
        row1 = ctk.CTkFrame(order_frame, fg_color="transparent")
        row1.pack(fill="x", padx=25, pady=10)
        
        # Sipariş numarası
        ctk.CTkLabel(row1, text="Sipariş No:", font=ctk.CTkFont(size=16, weight="bold", family="Helvetica"), 
                    text_color="white", width=100).pack(side="left")
        self.order_number = ctk.CTkEntry(row1, width=140, placeholder_text="ORD001",
                                        font=ctk.CTkFont(size=15, family="Helvetica"),
                                        fg_color=("#2a2a2a", "#3a3a3a"), corner_radius=10)
        self.order_number.pack(side="left", padx=(0, 20))
        
        # Tarih
        ctk.CTkLabel(row1, text="Tarih:", font=ctk.CTkFont(size=16, weight="bold", family="Helvetica"), 
                    text_color="white", width=70).pack(side="left")
        self.order_date = ctk.CTkEntry(row1, width=130, placeholder_text="DD/MM/YYYY",
                                      font=ctk.CTkFont(size=15, family="Helvetica"),
                                      fg_color=("#2a2a2a", "#3a3a3a"), corner_radius=10)
        self.order_date.pack(side="left", padx=(0, 20))
        # Otomatik tarih doldur
        self.order_date.insert(0, datetime.datetime.now().strftime("%d/%m/%Y"))
        
        # Müşteri adı
        ctk.CTkLabel(row1, text="Müşteri:", font=ctk.CTkFont(size=16, weight="bold", family="Helvetica"), 
                    text_color="white", width=80).pack(side="left")
        self.customer_name = ctk.CTkEntry(row1, width=200, placeholder_text="Müşteri Adı",
                                         font=ctk.CTkFont(size=15, family="Helvetica"),
                                         fg_color=("#2a2a2a", "#3a3a3a"), corner_radius=10)
        self.customer_name.pack(side="left")
        
        # İkinci satır: Ürün adı, renk, boyutlar, adet
        row2 = ctk.CTkFrame(order_frame, fg_color="transparent")
        row2.pack(fill="x", padx=25, pady=10)
        
        # Ürün adı
        ctk.CTkLabel(row2, text="Ürün:", font=ctk.CTkFont(size=16, weight="bold", family="Helvetica"), 
                    text_color="white", width=100).pack(side="left")
        self.product_name = ctk.CTkEntry(row2, width=180, placeholder_text="Ürün Adı",
                                        font=ctk.CTkFont(size=15, family="Helvetica"),
                                        fg_color=("#2a2a2a", "#3a3a3a"), corner_radius=10)
        self.product_name.pack(side="left", padx=(0, 20))
        
        # Renk
        ctk.CTkLabel(row2, text="Renk:", font=ctk.CTkFont(size=16, weight="bold", family="Helvetica"), 
                    text_color="white", width=70).pack(side="left")
        self.product_color = ctk.CTkEntry(row2, width=110, placeholder_text="Renk",
                                         font=ctk.CTkFont(size=15, family="Helvetica"),
                                         fg_color=("#2a2a2a", "#3a3a3a"), corner_radius=10)
        self.product_color.pack(side="left", padx=(0, 20))
        
        # Boyutlar
        ctk.CTkLabel(row2, text="Boyut:", font=ctk.CTkFont(size=16, weight="bold", family="Helvetica"), 
                    text_color="white", width=70).pack(side="left")
        self.product_size = ctk.CTkEntry(row2, width=110, placeholder_text="Boyut",
                                        font=ctk.CTkFont(size=15, family="Helvetica"),
                                        fg_color=("#2a2a2a", "#3a3a3a"), corner_radius=10)
        self.product_size.pack(side="left", padx=(0, 20))
        
        # Adet
        ctk.CTkLabel(row2, text="Adet:", font=ctk.CTkFont(size=16, weight="bold", family="Helvetica"), 
                    text_color="white", width=60).pack(side="left")
        self.quantity = ctk.CTkEntry(row2, width=90, placeholder_text="1",
                                    font=ctk.CTkFont(size=15, family="Helvetica"),
                                    fg_color=("#2a2a2a", "#3a3a3a"), corner_radius=10)
        self.quantity.pack(side="left")
        
        # Üçüncü satır: Mağaza adı
        row3 = ctk.CTkFrame(order_frame, fg_color="transparent")
        row3.pack(fill="x", padx=25, pady=10)
        
        ctk.CTkLabel(row3, text="🏪 Mağaza Adı:", font=ctk.CTkFont(size=16, weight="bold", family="Helvetica"), 
                    text_color="white", width=150).pack(side="left")
        self.store_name = ctk.CTkEntry(row3, width=300, placeholder_text="Mağaza adınızı girin",
                                      font=ctk.CTkFont(size=15, family="Helvetica"),
                                      fg_color=("#2a2a2a", "#3a3a3a"), corner_radius=10)
        self.store_name.pack(side="left")
        
        # Boşluk
        ctk.CTkLabel(order_frame, text="", height=15).pack()
    
    def create_settings_section(self):
        settings_frame = self.create_section_frame("⚙️ AYARLAR", ("#1a365d", "#2a4a6b"))
        
        self.create_input_row(settings_frame, "💰 Para Birimi:", "currency", "combobox", 
                             ["US Dollar", "Euro", "Türk Lirası"])
        
        self.create_input_row(settings_frame, "🌍 Mağaza Lokasyonu:", "store_location", "combobox",
                             ["Türkiye", "Amerika", "Avrupa"])
        
        self.create_input_row(settings_frame, "🏦 Banka Lokasyonu:", "bank_location", "combobox",
                             ["Türkiye", "Amerika", "Avrupa"])
        
        self.create_input_row(settings_frame, "📋 Vergi Numarası:", "tax_number", "radio",
                             [("Var", "yes"), ("Yok", "no")])
        
        self.create_input_row(settings_frame, "📢 Offsite Ads:", "offsite_ads", "radio",
                             [("%0", "0"), ("%12", "12"), ("%15", "15")])
        
        self.create_input_row(settings_frame, "🆓 Ücretsiz Listeleme:", "free_listing", "radio",
                             [("Yok", "no"), ("Var", "yes")])
        
        # Boşluk
        ctk.CTkLabel(settings_frame, text="", height=15).pack()
    
    def create_income_section(self):
        income_frame = self.create_section_frame("💰 GELİR", ("#0d4377", "#1e5f99"))
        
        self.create_input_row(income_frame, "💵 Satış Fiyatı ($):", "sale_price")
        self.create_input_row(income_frame, "📦 Kargo Ücreti ($):", "shipping_fee")
        self.create_input_row(income_frame, "🎁 Hediye Paketi Ücreti ($):", "gift_wrap_fee")
        self.create_input_row(income_frame, "🧾 Satış Vergisi ($):", "sales_tax")
        
        # İndirim oranı - yüzde olarak
        discount_frame = ctk.CTkFrame(income_frame, fg_color="transparent")
        discount_frame.pack(fill="x", padx=25, pady=10)
        
        discount_label = ctk.CTkLabel(
            discount_frame,
            text="🏷️ İndirim / Kupon (%):",
            font=ctk.CTkFont(size=16, weight="bold", family="Helvetica"),
            text_color="white",
            width=280,
            anchor="w"
        )
        discount_label.pack(side="left", padx=(0, 20))
        
        self.discount = ctk.CTkEntry(
            discount_frame,
            width=150,
            placeholder_text="Örn: 10 (%10 indirim için)",
            font=ctk.CTkFont(size=15, family="Helvetica"),
            fg_color=("#2a2a2a", "#3a3a3a"),
            border_color=("#6a0dad", "#8a2be2"),
            border_width=2,
            corner_radius=10
        )
        self.discount.pack(side="right", padx=(0, 25))
        
        # Boşluk
        ctk.CTkLabel(income_frame, text="", height=15).pack()
    
    def create_cost_section(self):
        cost_frame = self.create_section_frame("💸 MALİYET", ("#7b2d26", "#a73c2a"))
        
        self.create_input_row(cost_frame, "🏭 Ürün Maliyeti ($):", "product_cost")
        self.create_input_row(cost_frame, "👷 İşçilik Maliyeti ($):", "labor_cost")
        self.create_input_row(cost_frame, "📦 Paketleme Maliyeti ($):", "packaging_cost")
        self.create_input_row(cost_frame, "🚚 Kargo Maliyeti ($):", "shipping_cost")
        self.create_input_row(cost_frame, "📣 Reklam Maliyeti ($):", "advertising_cost")
        
        # Boşluk
        ctk.CTkLabel(cost_frame, text="", height=15).pack()
    
    def create_calculate_and_save_button(self):
        button_frame = ctk.CTkFrame(self.main_frame, fg_color="transparent")
        button_frame.pack(fill="x", padx=20, pady=25)
        
        self.calculate_btn = ctk.CTkButton(
            button_frame,
            text="🧮 HESAPLA",
            font=ctk.CTkFont(size=18, weight="bold", family="Helvetica"),
            height=60,
            width=220,
            fg_color=("#6a0dad", "#8a2be2"),
            hover_color=("#5a0b9d", "#7a1bd2"),
            corner_radius=15,
            command=self.calculate_profit
        )
        self.calculate_btn.pack(side="left", padx=(150, 30))
        
        self.save_btn = ctk.CTkButton(
            button_frame,
            text="💾 HESAPLA VE KAYDET",
            font=ctk.CTkFont(size=18, weight="bold", family="Helvetica"),
            height=60,
            width=280,
            fg_color=("#2e8b57", "#32cd32"),
            hover_color=("#267b47", "#2eb82e"),
            corner_radius=15,
            command=self.calculate_and_save
        )
        self.save_btn.pack(side="left")
    
    def create_result_section(self):
        self.result_frame = ctk.CTkFrame(
            self.main_frame,
            fg_color=("#1a365d", "#2a4a6b"),
            corner_radius=20
        )
        # Başlangıçta gizli
        
        self.result_title = ctk.CTkLabel(
            self.result_frame,
            text="📊 DETAYLI SONUÇLAR",
            font=ctk.CTkFont(size=22, weight="bold", family="Helvetica"),
            text_color="white"
        )
        self.result_title.pack(pady=(20, 15))
        
        self.result_text = ctk.CTkTextbox(
            self.result_frame,
            height=280,
            font=ctk.CTkFont(size=16, family="Consolas"),
            fg_color=("#0f0f23", "#1a1a2e"),
            text_color="white",
            corner_radius=15
        )
        self.result_text.pack(fill="both", expand=True, padx=25, pady=(0, 25))
    
    def normalize_store_name(self, store_name):
        """Mağaza adını normalize et - büyük/küçük harf duyarsız"""
        if not store_name:
            return ""
        
        # Tüm harfleri küçük yap, boşlukları kaldır, özel karakterleri temizle
        normalized = re.sub(r'[^a-zA-ZğüşıöçĞÜŞİÖÇ0-9]', '', store_name.lower().strip())
        return normalized
    
    def auto_connect_to_sheets(self):
        """Otomatik Google Sheets bağlantısı kur"""
        try:
            # Geçici credentials dosyası oluştur
            with tempfile.NamedTemporaryFile(mode='w', suffix='.json', delete=False) as temp_file:
                json.dump(self.embedded_credentials, temp_file)
                temp_credentials_path = temp_file.name
            
            # Google Sheets API bağlantısı
            scope = ["https://spreadsheets.google.com/feeds",
                    "https://www.googleapis.com/auth/drive"]
            
            creds = Credentials.from_service_account_file(temp_credentials_path, scopes=scope)
            self.gc = gspread.authorize(creds)
            
            # Geçici dosyayı sil
            os.unlink(temp_credentials_path)
            
            self.connection_status.configure(
                text="🟢 Google Sheets bağlantısı başarılı!",
                text_color=("#32cd32", "#32cd32")
            )
            
        except Exception as e:
            self.connection_status.configure(
                text=f"🔴 Bağlantı hatası: {str(e)[:30]}...",
                text_color=("#ff6b6b", "#ff6b6b")
            )
    
    def get_or_create_worksheet(self, store_name):
        """Mağaza adına göre worksheet al veya oluştur - normalize edilmiş"""
        try:
            sheet = self.gc.open_by_key(self.SPREADSHEET_ID)
            
            # Mağaza adını normalize et
            normalized_store_name = self.normalize_store_name(store_name)
            
            if not normalized_store_name:
                normalized_store_name = "genel"
            
            # Mevcut worksheetleri kontrol et (normalize edilmiş adlarla)
            existing_worksheets = sheet.worksheets()
            target_worksheet = None
            
            for ws in existing_worksheets:
                if self.normalize_store_name(ws.title) == normalized_store_name:
                    target_worksheet = ws
                    break
            
            # Bulunamazsa yeni oluştur
            if not target_worksheet:
                # Orijinal mağaza adını kullan (görsel için)
                display_name = store_name.strip() or "Genel"
                target_worksheet = sheet.add_worksheet(title=display_name, rows="1000", cols="20")
                
            return target_worksheet
            
        except Exception as e:
            raise Exception(f"Worksheet oluşturma hatası: {str(e)}")
    
    def setup_sheet_headers_and_formatting(self, worksheet):
        """Başlıkları ve modern formatlamayı ayarla"""
        headers = [
            "Mağaza Adı", "Sipariş Numarası", "Tarih", "Müşteri Adı", "Ürün Adı", "Renk", "Boyutlar", "Adet",
            "Satış Fiyatı", "İndirim Oranı", "Ürün Fiyatı", "Kargo", "Toplam Maliyet", "Net Kar", "Kar Marjı (%)"
        ]
        
        # İlk satırı kontrol et ve ekle
        try:
            first_row = worksheet.row_values(1)
            if not first_row or first_row != headers:
                worksheet.insert_row(headers, 1)
                
                # Modern başlık formatlaması
                worksheet.format('A1:O1', {
                    'backgroundColor': {'red': 0.26, 'green': 0.52, 'blue': 0.96},  # Modern mavi
                    'textFormat': {
                        'bold': True, 
                        'foregroundColor': {'red': 1, 'green': 1, 'blue': 1},
                        'fontSize': 11
                    },
                    'horizontalAlignment': 'CENTER',
                    'verticalAlignment': 'MIDDLE',
                    'borders': {
                        'top': {'style': 'SOLID', 'width': 2, 'color': {'red': 0.2, 'green': 0.4, 'blue': 0.8}},
                        'bottom': {'style': 'SOLID', 'width': 2, 'color': {'red': 0.2, 'green': 0.4, 'blue': 0.8}},
                        'left': {'style': 'SOLID', 'width': 1, 'color': {'red': 0.2, 'green': 0.4, 'blue': 0.8}},
                        'right': {'style': 'SOLID', 'width': 1, 'color': {'red': 0.2, 'green': 0.4, 'blue': 0.8}}
                    }
                })
                
                # Sütun genişliklerini ayarla
                dimension_updates = {
                    'A:A': 150,  # Mağaza Adı
                    'B:B': 140,  # Sipariş numarası
                    'C:C': 100,  # Tarih
                    'D:D': 150,  # Müşteri
                    'E:E': 200,  # Ürün
                    'O:O': 120   # Kar Marjı
                }
                
                for col_range, width in dimension_updates.items():
                    try:
                        worksheet.update_dimension_user_entered_format(col_range, {'width': width})
                    except:
                        pass
                
        except Exception as e:
            print(f"Başlık formatlaması hatası: {e}")
    
    def apply_profit_margin_colors(self, worksheet, row_number, profit_margin):
        """Sadece Kar Marjı sütununu (O sütunu) renklendir"""
        try:
            # Renk kodlaması - sadece O sütunu için
            if profit_margin < 0:
                color = {'red': 1, 'green': 0.4, 'blue': 0.4}  # Kırmızı
                text_color = {'red': 1, 'green': 1, 'blue': 1}  # Beyaz metin
            elif 0 <= profit_margin < 10:
                color = {'red': 1, 'green': 0.6, 'blue': 0.2}  # Turuncu
                text_color = {'red': 1, 'green': 1, 'blue': 1}  # Beyaz metin
            elif 10 <= profit_margin < 20:
                color = {'red': 1, 'green': 1, 'blue': 0.2}    # Sarı
                text_color = {'red': 0, 'green': 0, 'blue': 0}  # Siyah metin
            else:
                color = {'red': 0.4, 'green': 0.8, 'blue': 0.4}  # Yeşil
                text_color = {'red': 1, 'green': 1, 'blue': 1}  # Beyaz metin
            
            # Sadece Kar Marjı sütununu (O sütunu) renklendir
            cell_range = f'O{row_number}'
            worksheet.format(cell_range, {
                'backgroundColor': color,
                'textFormat': {
                    'bold': True,
                    'foregroundColor': text_color,
                    'fontSize': 11
                },
                'horizontalAlignment': 'CENTER',
                'borders': {
                    'top': {'style': 'SOLID', 'width': 1, 'color': {'red': 0.8, 'green': 0.8, 'blue': 0.8}},
                    'bottom': {'style': 'SOLID', 'width': 1, 'color': {'red': 0.8, 'green': 0.8, 'blue': 0.8}},
                    'left': {'style': 'SOLID', 'width': 1, 'color': {'red': 0.8, 'green': 0.8, 'blue': 0.8}},
                    'right': {'style': 'SOLID', 'width': 1, 'color': {'red': 0.8, 'green': 0.8, 'blue': 0.8}}
                }
            })
            
            # Diğer hücrelere modern alternatif satır rengi uygula
            if row_number % 2 == 0:  # Çift satırlar
                other_color = {'red': 0.97, 'green': 0.97, 'blue': 0.97}  # Açık gri
            else:  # Tek satırlar
                other_color = {'red': 1, 'green': 1, 'blue': 1}  # Beyaz
            
            # A'dan N'ye kadar (O hariç) diğer sütunları formatla
            other_range = f'A{row_number}:N{row_number}'
            worksheet.format(other_range, {
                'backgroundColor': other_color,
                'textFormat': {
                    'fontSize': 10,
                    'foregroundColor': {'red': 0.2, 'green': 0.2, 'blue': 0.2}
                },
                'borders': {
                    'top': {'style': 'SOLID', 'width': 1, 'color': {'red': 0.9, 'green': 0.9, 'blue': 0.9}},
                    'bottom': {'style': 'SOLID', 'width': 1, 'color': {'red': 0.9, 'green': 0.9, 'blue': 0.9}},
                    'left': {'style': 'SOLID', 'width': 1, 'color': {'red': 0.9, 'green': 0.9, 'blue': 0.9}},
                    'right': {'style': 'SOLID', 'width': 1, 'color': {'red': 0.9, 'green': 0.9, 'blue': 0.9}}
                }
            })
            
        except Exception as e:
            print(f"Renk uygulama hatası: {e}")
    
    def get_float_value(self, widget):
        try:
            value = widget.get().replace(',', '.')
            return float(value) if value else 0.0
        except ValueError:
            return 0.0
    
    def get_string_value(self, widget):
        return widget.get().strip()
    
    def calculate_profit(self):
        try:
            self.calculation_results = self.perform_calculation()
            self.display_results()
            
        except Exception as e:
            messagebox.showerror("Hata", f"Hesaplama sırasında bir hata oluştu: {str(e)}")
    
    def perform_calculation(self):
        # Gelir hesaplaması
        sale_price = self.get_float_value(self.sale_price)
        shipping_fee = self.get_float_value(self.shipping_fee)
        gift_wrap_fee = self.get_float_value(self.gift_wrap_fee)
        sales_tax = self.get_float_value(self.sales_tax)
        discount_percent = self.get_float_value(self.discount)  # Yüzde olarak al
        
        # İndirim miktarını hesapla (satış fiyatının yüzdesi olarak)
        discount_amount = sale_price * (discount_percent / 100)
        
        total_revenue = sale_price + shipping_fee + gift_wrap_fee + sales_tax - discount_amount
        
        # Maliyet hesaplaması
        product_cost = self.get_float_value(self.product_cost)
        labor_cost = self.get_float_value(self.labor_cost)
        packaging_cost = self.get_float_value(self.packaging_cost)
        shipping_cost = self.get_float_value(self.shipping_cost)
        advertising_cost = self.get_float_value(self.advertising_cost)
        
        # Etsy ücretleri
        transaction_fee = sale_price * 0.065  # %6.5 işlem ücreti
        payment_fee = total_revenue * 0.04 + 0.30  # %4 + $0.30 ödeme ücreti
        listing_fee = 0.20  # $0.20 listeleme ücreti
        
        # Offsite Ads ücreti
        offsite_ads_rate = float(self.offsite_ads.get())
        offsite_ads_fee = sale_price * (offsite_ads_rate / 100)
        
        total_etsy_fees = transaction_fee + payment_fee + listing_fee + offsite_ads_fee
        
        # Toplam maliyet = ürün maliyeti + kargo maliyeti + etsy komisyonları
        total_cost = product_cost + shipping_cost + total_etsy_fees
        
        # Net kar = gelir - toplam maliyet
        net_profit = total_revenue - total_cost
        profit_margin = (net_profit / total_revenue * 100) if total_revenue > 0 else 0
        
        return {
            'sale_price': sale_price,
            'total_revenue': total_revenue,
            'product_cost': product_cost,
            'shipping_cost': shipping_cost,
            'total_etsy_fees': total_etsy_fees,
            'total_cost': total_cost,
            'net_profit': net_profit,
            'profit_margin': profit_margin,
            'transaction_fee': transaction_fee,
            'payment_fee': payment_fee,
            'listing_fee': listing_fee,
            'offsite_ads_fee': offsite_ads_fee,
            'discount_percent': discount_percent,
            'discount_amount': discount_amount,
            'labor_cost': labor_cost,
            'packaging_cost': packaging_cost,
            'advertising_cost': advertising_cost
        }
    
    def display_results(self):
        results = self.calculation_results
        
        profit_status = "KAR" if results['net_profit'] >= 0 else "ZARAR"
        profit_symbol = "📈" if results['net_profit'] >= 0 else "📉"
        
        # Kar marjına göre durum ikonu
        margin = results['profit_margin']
        if margin < 0:
            margin_icon = "🔴"
            margin_status = "ZARAR"
        elif 0 <= margin < 10:
            margin_icon = "🟠"
            margin_status = "DÜŞÜK KAR"
        elif 10 <= margin < 20:
            margin_icon = "🟡"
            margin_status = "ORTA KAR"
        else:
            margin_icon = "🟢"
            margin_status = "YÜKSEK KAR"
        
        result_text = f"""
{profit_symbol} DETAYLI HESAPLAMA SONUÇLARI {profit_symbol}

💰 GELİR ANALİZİ
════════════════════════════════════════════════════════
Satış Fiyatı: ${results['sale_price']:.2f}
İndirim (%{results['discount_percent']:.1f}): -${results['discount_amount']:.2f}
Toplam Gelir: ${results['total_revenue']:.2f}

💳 ETSY ÜCRETLERİ
════════════════════════════════════════════════════════
• İşlem Ücreti (%6.5):      ${results['transaction_fee']:.2f}
• Ödeme İşleme Ücreti:      ${results['payment_fee']:.2f}
• Listeleme Ücreti:         ${results['listing_fee']:.2f}
• Offsite Ads Ücreti:       ${results['offsite_ads_fee']:.2f}
• Toplam Etsy Ücretleri:    ${results['total_etsy_fees']:.2f}

💸 MALİYET ANALİZİ
════════════════════════════════════════════════════════
Ürün Maliyeti:              ${results['product_cost']:.2f}
Kargo Maliyeti:             ${results['shipping_cost']:.2f}
Etsy Komisyonları:          ${results['total_etsy_fees']:.2f}
Toplam Maliyet:             ${results['total_cost']:.2f}

🎯 SON DURUM
════════════════════════════════════════════════════════
NET {profit_status}:               ${abs(results['net_profit']):.2f}
Kar Marjı:                  %{results['profit_margin']:.2f}

{margin_icon} DURUM: {margin_status}

{"🎉 Mükemmel! Çok karlı bir satış!" if results['profit_margin'] >= 20 else 
 "✅ İyi! Karlı bir satış." if results['profit_margin'] >= 10 else
 "⚠️ Dikkat! Düşük kar marjı." if results['profit_margin'] >= 0 else
 "🚨 UYARI! Zararda bir satış!"}
"""
        
        # Sonuç metnini güncelle
        self.result_text.delete("1.0", "end")
        self.result_text.insert("1.0", result_text)
        
        # Sonuç çerçevesini göster
        self.result_frame.pack(fill="x", padx=20, pady=20)
        
        # Sonuç bölümüne kaydır
        self.main_frame._parent_canvas.yview_moveto(1.0)
    
    def calculate_and_save(self):
        try:
            if not self.gc:
                messagebox.showerror("Hata", "Google Sheets API bağlantısı yok!")
                return
            
            store_name = self.get_string_value(self.store_name)
            
            if not store_name:
                messagebox.showerror("Hata", "Lütfen mağaza adını girin!")
                return
            
            # Hesaplamayı yap
            self.calculation_results = self.perform_calculation()
            self.display_results()
            
            # Worksheet'i al veya oluştur
            self.worksheet = self.get_or_create_worksheet(store_name)
            
            # Başlıkları ve formatlamayı ayarla
            self.setup_sheet_headers_and_formatting(self.worksheet)
            
            # Sipariş bilgilerini al - doğru sırayla
            order_data = [
                store_name,  # Mağaza Adı
                self.get_string_value(self.order_number),  # Sipariş Numarası
                self.get_string_value(self.order_date),  # Tarih
                self.get_string_value(self.customer_name),  # Müşteri Adı
                self.get_string_value(self.product_name),  # Ürün Adı
                self.get_string_value(self.product_color),  # Renk
                self.get_string_value(self.product_size),  # Boyutlar
                self.get_string_value(self.quantity) or "1",  # Adet
                f"${self.calculation_results['sale_price']:.2f}",  # Satış Fiyatı
                f"%{self.calculation_results['discount_percent']:.1f}",  # İndirim Oranı (yüzde)
                f"${self.calculation_results['product_cost']:.2f}",  # Ürün Fiyatı (maliyet)
                f"${self.calculation_results['shipping_cost']:.2f}",  # Kargo (maliyet)
                f"${self.calculation_results['total_cost']:.2f}",  # Toplam Maliyet
                f"${self.calculation_results['net_profit']:.2f}",  # Net Kar
                f"%{self.calculation_results['profit_margin']:.1f}"  # Kar Marjı
            ]
            
            # Gerekli alanları kontrol et
            if not all([order_data[1], order_data[3], order_data[4]]):  # Sipariş no, müşteri, ürün
                messagebox.showerror("Hata", "Sipariş Numarası, Müşteri Adı ve Ürün Adı alanları zorunludur!")
                return
            
            # Sheets'e kaydet
            self.worksheet.append_row(order_data)
            
            # Yeni eklenen satırın numarasını bul ve renklendir
            all_rows = self.worksheet.get_all_values()
            new_row_number = len(all_rows)
            
            # Kar marjına göre renklendirme uygula
            self.apply_profit_margin_colors(self.worksheet, new_row_number, self.calculation_results['profit_margin'])
            
            messagebox.showinfo("✅ Başarılı", f"📊 Sipariş bilgileri '{store_name}' sayfasına kaydedildi!\n🎨 Kar marjı sütunu renklendirildi.\n📈 Modern tasarım uygulandı.")
            
            # Formu temizle
            self.clear_form()
            
        except Exception as e:
            messagebox.showerror("Kayıt Hatası", f"Google Sheets'e kayıt sırasında hata oluştu:\n{str(e)}")
    
    def clear_form(self):
        # Sipariş bilgilerini temizle (mağaza adı hariç)
        self.order_number.delete(0, "end")
        self.customer_name.delete(0, "end")
        self.product_name.delete(0, "end")
        self.product_color.delete(0, "end")
        self.product_size.delete(0, "end")
        self.quantity.delete(0, "end")
        self.quantity.insert(0, "1")
        
        # Yeni tarih ekle
        self.order_date.delete(0, "end")
        self.order_date.insert(0, datetime.datetime.now().strftime("%d/%m/%Y"))
        
        # Finansal bilgileri temizle
        for field in ['sale_price', 'shipping_fee', 'gift_wrap_fee', 'sales_tax', 
                     'discount', 'product_cost', 'labor_cost', 'packaging_cost', 
                     'shipping_cost', 'advertising_cost']:
            widget = getattr(self, field)
            widget.delete(0, "end")
    
    def run(self):
        self.root.mainloop()

# Uygulama başlatma
if __name__ == "__main__":
    try:
        app = EtsyProfitCalculatorAdvanced()
        app.run()
    except ImportError as e:
        missing_lib = str(e).split("'")[1] if "'" in str(e) else "gerekli kütüphane"
        print(f"Hata: {missing_lib} kütüphanesi bulunamadı!")
        print("Lütfen şu komutları çalıştırın:")
        print("pip install customtkinter gspread google-auth google-auth-oauthlib google-auth-httplib2")
    except Exception as e:
        print(f"Uygulama başlatılırken hata oluştu: {e}")