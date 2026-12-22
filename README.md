# Fiyat Teklifi Hesaplayıcı

Python ve Tkinter ile geliştirilmiş masaüstü fiyat teklifi uygulaması. Excel veya CSV kataloglarından ürünleri SQLite veritabanına aktarır, teklif kalemlerini hazırlar ve sonuçları JSON, Excel, PDF veya yazdırılabilir HTML olarak dışa aktarır.

## Özellikler

- Firma adı, adres, iletişim bilgileri ve logo ayarları
- Müşteri, teklif numarası, tarih ve sunuş metni alanları
- Marka bazlı katalog yükleme
- Excel (`.xlsx`, `.xls`) ve CSV desteği
- TL, EUR ve USD para birimi desteği
- SQLite üzerinde ürün arama ve manuel ürün ekleme/güncelleme
- Miktar, birim fiyat, iskonto ve KDV hesaplamaları
- Döviz bazlı toplam ve genel toplam özetleri
- Teklifleri JSON olarak kaydetme ve yeniden açma
- A4 PDF, Excel çalışma kitabı veya yazdırma önizleme çıktıları
- Otomatik artan teklif numarası

## Gereksinimler

- Python 3.10 veya üzeri
- Masaüstü ortamında çalışan Tkinter
- İnternet bağlantısı gerektirmez

Python paketleri:

```text
pandas
openpyxl
reportlab
```

## Kurulum

1. Depoyu klonlayın:

```bash
git clone https://github.com/topicx24/teklif.git
cd teklif
```

2. Sanal ortam oluşturup etkinleştirin:

```bash
python -m venv .venv

# Windows
.venv\Scripts\activate

# Linux/macOS
source .venv/bin/activate
```

3. Bağımlılıkları yükleyin:

```bash
python -m pip install pandas openpyxl reportlab
```

Linux'ta Tkinter sistem paketi eksik olabilir:

```bash
sudo apt install python3-tk
```

## Çalıştırma

```bash
python TLF.py
```

## Kullanım

1. **Firma Ayarları** bölümünden şirket bilgilerini ve logo dosyasını tanımlayın.
2. Marka seçimi yapın ve **Katalog Yükle** seçeneğiyle Excel veya CSV dosyasını içe aktarın.
3. Ürün kodu arayarak veya katalogdan seçim yaparak teklif kalemlerini ekleyin.
4. Miktar, birim fiyat, iskonto oranı ve KDV oranını düzenleyin.
5. Tekliften JSON kaydı oluşturabilir; PDF, Excel veya yazdırma çıktısı alabilirsiniz.

## Dosya Yapısı

| Dosya | Açıklama |
| --- | --- |
| `TLF.py` | Uygulamayı başlatan giriş noktası |
| `main_window.py` | Tkinter kullanıcı arayüzü ve teklif işlemleri |
| `teklif_io.py` | JSON, PDF, Excel ve yazdırma çıktı işlemleri |
| `catalog_service.py` | Excel/CSV kataloglarını okuma ve ayrıştırma |
| `database_service.py` | SQLite ürün veritabanı işlemleri |
| `models.py` | Ürün ve marka veri modelleri |
| `formatters.py` | Para, sayı ve döviz biçimlendirme yardımcıları |

## Otomatik Oluşan Dosyalar

Uygulama çalışma dizininde aşağıdaki dosyaları oluşturabilir veya kullanabilir:

- `katalog.db`: SQLite ürün kataloğu
- `firma_ayarları.json`: Firma antet bilgileri ve logo yolu
- `teklif_sayaci.json`: Otomatik teklif numarası sayacı
- `logo.png`: Varsayılan logo yolu

## Veri Kaynakları

Katalog dosyaları sütun adlarına göre yorumlanır. Genel olarak ürün kodu, açıklama ve fiyat sütunları bulunmalıdır. Para birimi `TL`, `EUR` veya `USD` olarak; dosya hücresi biçiminden veya kullanıcı seçimiyle belirlenebilir.

## Lisans

Bu proje için henüz lisans dosyası eklenmemiştir.
