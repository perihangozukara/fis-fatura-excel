# FişFatura Excel

PDF fiş ve faturalarındaki temel alanları okuyup Excel'e aktaran ücretsiz, Windows masaüstü aracı.

## İndir

**Son Windows sürümü:** [FisFaturaExcel-0.2.0-Windows.zip](https://github.com/perihangozukara/fis-fatura-excel/releases/latest)

ZIP içinden `FisFaturaExcel.exe` dosyasını çıkarıp çalıştırın. Python kurulumu gerekmez. Taranmış belge ve fotoğraflar için OCR bileşenleri ayrıca gerekir; ayrıntılar aşağıda.

> Bu EXE dijital olarak imzalanmamıştır. Windows güvenlik uyarısı gösterebilir. Yalnızca bu GitHub deposunun Releases bölümünden indirdiğiniz dosyayı çalıştırın.

## Kullanım

1. PDF, PNG veya JPG/JPEG belgeleri ekleyin.
2. Çıkarılan bilgileri kaynak belgeyle karşılaştırın; hücreye çift tıklayarak düzeltebilirsiniz.
3. `Excel oluştur` ile XLSX dosyasını kaydedin.
4. XLSX'i Excel, LibreOffice Calc veya Google E-Tablolar ile açın. Google E-Tablolar için Drive'a yüklemeniz gerekir.

Uygulama dosyaları bilgisayarda işler ve uygulama içinden internete göndermez. Google Drive'a yükleme yaparsanız dosya Google hizmetine aktarılır.

## Özellikler

- PDF, PNG, JPG ve JPEG belgeleri tek tek veya klasörden ekleme
- Belge türü, tarih, satıcı, VKN/TCKN, ara toplam, KDV ve genel toplam alanlarını çıkarma
- Çıkarılan hücreleri düzenleme, seçili kayıtları tablodan silme ve kaynak belgeyi açma
- Excel uyumlu XLSX dışa aktarma
- Eksik veya tutarsız alanlar için kontrol uyarıları

## Sınırlar

- Dijital PDF'lerde yaygın metin düzenlerini sezgisel kurallarla okur; karmaşık veya şifreli belgeler doğru çözülemeyebilir.
- Taranmış PDF ve fotoğraflar için yerel Tesseract (`tur` ve `eng` dil verileriyle) gerekir. Taranmış PDF sayfaları için ayrıca Poppler `pdftoppm` gerekir. Bu araçlar EXE'ye dahil değildir.
- Sonuçlar muhasebe veya vergi doğrulaması değildir. Tutarları ve diğer alanları asıl belgeyle karşılaştırın.
- Uygulama sürükle-bırak desteklemez.

## Sentetik deneme belgeleri

`ornek-belgeler` klasöründeki PDF'ler kurgu firma/numaralarla üretilmiş sentetik örneklerdir; gerçek faturalar değildir. Beklenen alanlar `ornek-belgeler/ORNEKLER.md` dosyasında listelenir.

## Geliştirici bilgisi

- Windows, Python 3.10+ ve Tk gerekir.
- Kaynaktan çalıştırmak için `python app.py`.
- Kontrolleri çalıştırmak için `python verify.py`.
- EXE oluşturmak için `python -m pip install pyinstaller` ardından `python -m PyInstaller --noconfirm --clean --onefile --windowed --name FisFaturaExcel app.py`.
- Bu sürüm Python 3.14.7 ve PyInstaller 6.22.3 ile oluşturulmuştur. PyInstaller'ın Python 3.14 desteği 6.15 sürümünde eklendi.

## Lisans

MIT. Ayrıntılar için [LICENSE](LICENSE) dosyasına bakın.
