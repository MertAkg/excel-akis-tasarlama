# Excel Akış Tasarlama Şablonu

🇬🇧 [English](README.md) · 🇹🇷 **Türkçe**

Süreç akışlarını tablodan otomatik çizen, makrolu bir Excel şablonu. Adımları ve aralarındaki bağlantıları iki sayfaya yazıyorsunuz, VBA makrosu akış şemasını şekiller ve oklarla kendisi çiziyor. Visio veya başka bir araç gerekmiyor. Akış güncellenecekse tabloyu değiştirip **Akışı yenile** butonuna basmanız yeterli.

![Excel](https://img.shields.io/badge/Excel-217346?logo=microsoftexcel&logoColor=white)
![VBA](https://img.shields.io/badge/VBA-makro-5C2D91)
![İş Analizi](https://img.shields.io/badge/kullan%C4%B1m-s%C3%BCre%C3%A7%20modelleme-orange)

![Akış önizlemesi](docs/akis-onizleme.png)
*Örnek akış: bir yazılım talebinin alınmasından canlıya geçişe kadarki adımlar (27 adım, 31 bağlantı). Görsel okunabilsin diye üç satıra bölündü; Excel'de akış tek satır halinde çizilir.*

## Neden?

<!-- TODO (Mert): Bu şablonu hangi ihtiyaçtan yola çıkarak yaptığını 2-3 cümleyle yaz.
     Örn: "Ekibimizde süreç dokümanları Visio/PowerPoint'te elle çiziliyordu; her değişiklikte
     şema baştan düzenleniyordu..." Kaç süreçte / kaç kişi tarafından kullanıldığı biliniyorsa ekle. -->

Süreç şemalarını elle çizmek, en küçük değişiklikte kutuları ve okları yeniden düzenlemek demek. Bu şablonda akışın kaynağı bir tablo. Şemayı tablodan makro üretiyor. Böylece:

- Adım eklemek ya da çıkarmak bir satır değişikliğiyle hallediliyor.
- Excel'i olan herkes akışı güncelleyebiliyor, ek lisans gerekmiyor.
- Sorumlu, açıklama ve doküman linki gibi bilgiler şemanın içinde, adıma tıklayınca görünüyor.

## Özellikler

- **Tablodan otomatik çizim:** `Adımlar` ve `Bağlantılar` sayfalarındaki veriden akış şeması oluşturur.
- **Üç şekil tipi:** Adım (dikdörtgen), Karar (eşkenar dörtgen), Başla/Bitir (oval).
- **Koşullu oklar:** Karar adımlarından çıkan oklara "Evet / Hayır / Revizyon" gibi etiketler yazılabilir.
- **Otomatik yerleşim:**
  - Adımın sütunu, başlangıçtan o adıma giden en uzun yola göre belirlenir.
  - Bir adımdan birden fazla ok çıkıyorsa en uzun devam eden kol ana hatta kalır, diğerleri yan hatta açılır.
  - Geriye dönen oklar (revizyon, düzeltme döngüleri) akışın altındaki ayrı bir koridordan çizilir, kutuların üstünden geçmez.
  - Adımlar arasındaki boşluk, en uzun koşul etiketine göre otomatik genişler.
- **İki yön:** Soldan sağa veya yukarıdan aşağıya.
- **Tıklanabilir detay:** Bir adıma tıklayınca sorumlu, açıklama ve link gösterilir. Link varsa açmak isteyip istemediğinizi sorar. Linkli adımlar kalın çerçeveyle çizilir.
- **Veri doğrulama:** Tekrarlanan veya boşluk içeren ID'ler, boş adım adları ve var olmayan adımlara giden oklar formüllerle işaretlenir.
- **Görünüm ayarları:** Kutu boyutları, boşluklar, yazı tipi ve boyutu, sorumlunun gösterilip gösterilmeyeceği `Ayarlar` sayfasından değiştirilir. Renkler için hücrelerin dolgu rengini değiştirmek yeterli; makro rengi hücreden okur.

## Dosya Yapısı

| Dosya | İçerik |
|---|---|
| `Akis_Tasarlama.xlsm` | Makrosu içinde, örnek akışla birlikte kullanıma hazır şablon |
| `src/AkisCizim.bas` | VBA modülünün kaynak kodu (incelemek veya başka bir dosyaya aktarmak için) |
| `docs/akis-onizleme.png` | Örnek akışın görüntüsü |

**Çalışma kitabındaki sayfalar:**

| Sayfa | Ne yapılır? |
|---|---|
| `Kullanım` | Kurulum ve kullanım talimatları |
| `Adımlar` | ID, Adım Adı, Şekil, Sorumlu, Açıklama, Link |
| `Bağlantılar` | Kimden, Kime, Koşul (her ok ayrı bir satır) |
| `Ayarlar` | Boyut, boşluk, yazı tipi, yön ve renk ayarları |
| `Akış` | Makronun çizdiği şema |

## Kullanım

1. `Akis_Tasarlama.xlsm` dosyasını indirip açın ve makroları etkinleştirin.
   - Makrolar engellenirse dosyaya sağ tıklayın → *Özellikler* → *Engellemeyi kaldır*.
2. `Adımlar` sayfasına adımları girin. ID'ler boşluksuz ve benzersiz olmalı (S01, S02 …).
3. `Bağlantılar` sayfasına okları girin. Bir adımdan birden fazla ok çıkıyorsa her ok ayrı bir satır olmalı.
4. `Kontrol` sütunlarında `OK` dışında bir değer varsa ilgili satırı düzeltin.
5. `Akış` sayfasındaki **Akışı yenile** butonuna basın. İlk kullanımda buton yoksa *Alt+F8 → AkisiCiz → Çalıştır* ile başlatın.

> Sarı zeminli ve mavi yazılı hücreler doldurulacak alanlardır. Gri zeminli hücrelerde formül var, bunları değiştirmeyin.

**Makroyu kendi dosyanıza eklemek isterseniz:** Alt+F11 ile VBA düzenleyicisini açın, *File → Import File…* menüsünden `src/AkisCizim.bas` dosyasını seçin. Dosyanızda `Adımlar`, `Bağlantılar`, `Ayarlar` ve `Akış` sayfalarının bulunması gerekir.

## Teknik Notlar

- Saf VBA ile yazıldı. Harici kütüphane, eklenti veya referans kullanılmıyor.
- Yerleşim için bağlantılar bir yönlü çizge olarak ele alınıyor. Önce DFS ile geri dönen kenarlar (döngüler) bulunuyor. Kalan çizgede her adıma en uzun yol mesafesine göre bir sıra (katman) atanıyor. Ardından yan kollar çakışmayacak şekilde boş sütunlara/satırlara yerleştiriliyor.
- Türkçe karakterler kodda `ChrW()` ile üretiliyor. Bu sayede modül, farklı bölge ayarlarına sahip Excel kurulumlarında da bozulmadan içe aktarılabiliyor.
- Windows'taki masaüstü Excel için hazırlandı.
<!-- TODO (Mert): Mac Excel'de test ettiysen buraya ekle. -->

## Geliştirici

**Mert Akgündüz** · [LinkedIn](https://www.linkedin.com/in/mert-akg%C3%BCnd%C3%BCz-350b02149/) · [GitHub](https://github.com/MertAkg)
