# Excel Contact List Cleanup (Python Veri Temizleme Otomasyonu)

## Proje Hakkında
Bu proje, Freelancer.com üzerindeki **"Excel Contact List Cleanup"** ilanı referans alınarak geliştirilen bir Python otomasyon aracıdır.

Müşterilerin elinde bulunan; tekrar eden kayıtlar, yazım hataları, eksik alanlar ve tutarsız formatlar (isim, telefon, e-posta, adres) içeren düzensiz müşteri iletişim listelerinin, Excel formülleri veya VBA makroları kullanılmadan **tamamen Python ile** otomatik olarak temizlenmesini amaçlar. Projenin sonunda verilerin doğrudan bir CRM sistemine aktarılabilecek temizlikte, değişiklik raporu içeren bir Excel (`.xlsx`) dosyası olarak dışa aktarılması hedeflenmektedir.

---

## Neler Yapılacak? (Proje Kapsamı)

1. **Test Veri Seti Üretimi:** Gerçek müşteri verisine erişim olmadığı için, ilanda tanımlanan tüm veri bozukluklarını (tekrarlı satırlar, bozuk telefon formatları, büyük/küçük harf karmaşası, eksik alanlar) içeren gerçekçi bir sahte (sentetik) Excel tablosu oluşturulacak.
2. **Standart Formatlama:**
   * İsim ve soyisimlerin baş harflerinin büyütülmesi (`Title Case`).
   * E-posta adreslerinin tamamının küçük harfe çevrilmesi.
   * Telefon numaralarının uluslararası formata (`+90...`, `+44...` vb.) dönüştürülmesi.
   * Adres bilgilerinin (sokak, şehir, eyalet/il, posta kodu, ülke) tutarlı hale getirilmesi.
3. **Tekrar Silme ve Akıllı Birleştirme:** Aynı kişi veya şirkete ait tekrar eden (veya ufak yazım farklılıkları bulunan) satırların tespit edilerek, farklı satırlara dağılmış boş olmayan bilgilerin veri kaybı olmadan tek satırda birleştirilmesi.
4. **Eksik Bilgi Tamamlama ve Yazım Düzeltme:** Tablonun diğer satırlarında yer alan bilgilerden yararlanarak eksik ünvan, şirket, şehir veya eyalet kısaltmalarının otomatik doldurulması ve belirgin yazım hatalarının giderilmesi.
5. **Temiz Çıktı ve Değişiklik Günlüğü (Change Log):** Orijinal sütun sırasını bozmadan yeni bir `.xlsx` dosyası üretilmesi, düzenlenen hücrelerin renklendirilmesi ve yapılan tüm işlemlerin ayrı bir `Change_Log` sekmesinde raporlanması.

---

## Kullanılacak Teknolojiler ve Kütüphaneler
* **Dil:** Python 3
* **Kütüphaneler:**
  * `pandas` – Excel verisini okuma, işleme, gruplama ve temizleme
  * `openpyxl` – Excel çıktısı oluşturma, hücre renklendirme ve `Change_Log` sekmesi ekleme
  * `Faker` – Test amaçlı sahte (sentetik) kirli veri seti üretme
  * `phonenumbers` – Telefon numaralarını uluslararası standarda çevirme
  * `rapidfuzz` – Yazım hatalı benzer kayıtları eşleştirme
  * `re` – Metin ve adres kalıplarını düzenleme

---

## Proje İlerleme Durumu

### Tamamlanan Aşamalar
- [x] Proje kapsamının, hedeflerinin ve kullanılacak kütüphanelerin belirlenmesi.
- [x] Geliştirme ortamının kurulması.
- [x] İlandaki kirli veri senaryolarını simüle eden sahte (sentetik) Excel tablosunun oluşturulması.
- [x] Oluşturulan Excel dosyasının Python ile okunup ekranda (konsolda) görüntülenmesi.

### Sıradaki Aşamalar
- [ ] İsim, e-posta, telefon ve adres sütunları için standart formatlama fonksiyonlarının yazılması.
- [ ] Tekrar eden ve benzer kayıtları yakalayıp tek satırda birleştiren algoritmanın geliştirilmesi.
- [ ] Tablo içi eşleştirme ile eksik alanların doldurulması ve yazım hatalarının düzeltilmesi.
- [ ] Orijinal sütun düzenini koruyan temiz `.xlsx` çıktısının üretilmesi, değişen hücrelerin renklendirilmesi ve `Change_Log` sekmesinin oluşturulması.
- [ ] *(Opsiyonel)* Kullanıcının dosya seçebilmesi için basit bir arayüz (`tkinter`) eklenmesi.

---

## Mevcut Durumun Çalıştırılması
Projede şu an için test verisi oluşturma ve oluşturulan tabloyu okuyup ekrana yazdırma adımlarına kadar gelindi.

```bash
# Gerekli kütüphanelerin kurulumu
pip install pandas openpyxl faker

# 1. Sahte kirli Excel tablosunu oluşturur
python veri_olustur.py

# 2. Oluşturulan tabloyu okuyup ekranda gösterir
python main.py
