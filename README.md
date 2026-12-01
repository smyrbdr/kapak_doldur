# Sınav Kapağı Doldurma Aracı

Not giriş Excel'i ile boş sınav kapağından, her öğrenci için doldurulmuş üst kapak üretir. Her kapakta ad-soyad, kutulara yazılmış ve baloncukları karalanmış öğrenci numarası, soru puanları ve toplam yer alır.

Bütün işlem tarayıcıda yapılır, dosyalar hiçbir sunucuya gönderilmez.

## Kullanım

1. **Not giriş Excel'i:** Başlık satırında `Öğrenci Numarası`, `Ad`, `Soyad`, `Soru 1 … Soru n` ve `Total` (veya `Toplam`) sütunları olmalı. Soru hücreleri boş olan öğrenci sınava girmemiş sayılır.
2. **Boş kapak:**
   - **PDF yüklenirse** çıktı tek bir PDF olur, sistemlere doğrudan yüklenebilir. Kapağı Word'den *Farklı Kaydet → PDF* ile almak en iyisi; taranmış PDF çalışmaz.
   - **Word (.docx) yüklenirse** çıktı tüm kapakları içeren tek bir Word dosyası olur. Bunu Word'de açıp *Farklı Kaydet → PDF* ile PDF'e çevirin.
3. Kontrol bölümündeki uyarılara bakın: soru sayısı uyuşmazlığı, üst sınırı aşan puan, tutmayan toplam, ızgaraya sığmayan numara.
4. **Kapakları oluştur**'a basın, önizlemeden birkaç sayfaya bakın ve indirin.

Öğrenci numarası ızgaradaki sütun sayısına göre başına sıfır eklenerek yazılır (8 haneli numara, 9 sütunlu ızgarada `0` ile başlar). Numara ızgarası otomatik bulunur. Baloncuklar kaymışsa *Numara alanı ayarı* bölümünden değerleri düzeltip yeniden oluşturun.

## GitHub Pages'te yayınlama

1. GitHub'da yeni bir depo açın (örneğin `kapak-doldur`) ve bu klasördeki dosyaların tamamını depo köküne yükleyin.
2. *Settings → Pages* bölümünde *Source* olarak `Deploy from a branch`, dal olarak `main` ve klasör olarak `/ (root)` seçin.
3. Birkaç dakika sonra araç `https://<kullanıcı-adı>.github.io/kapak-doldur/` adresinde açılır.

Yerelde denemek için klasörde `python -m http.server` çalıştırıp `http://localhost:8000` adresini açabilirsiniz. Dosyayı çift tıklayarak açmak çalışmaz, çünkü yazı tipleri sunucu üzerinden yüklenir.

## Kullanılan kütüphaneler

`lib/` klasöründe: pdf.js (Apache-2.0), pdf-lib ve @pdf-lib/fontkit (MIT), SheetJS xlsx (Apache-2.0), JSZip (MIT).
`fonts/` klasöründe: Liberation Sans Narrow (GPLv2, yazı tipi istisnası ile).
