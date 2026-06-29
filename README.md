# X (Twitter) Scraper Analizi: `twikit`

`twikit`, X'in dahili web GraphQL API'sini kullanan, asenkron yapıda kurulmuş ve özellikle bot otomasyonu ile tweet gönderme/okuma işlevlerini kolaylaştıran modern bir Python kütüphanesidir.

---

## 📊 Kütüphane Bilgileri ve Durum Değerlendirmesi

| Parametre | Detay / Durum |
| :--- | :--- |
| **Bakım Durumu (Maintenance)** | **ZAYIF / GECİKMELİ** |
| **Son Sürüm** | v2.3.3 (7 Şubat 2025) |
| **Geliştirici / Kaynak** | [d60/twikit](https://github.com/d60/twikit) |
| **Çalışma Yöntemi** | Web GraphQL API İstek Taklidi & Çerez (Cookie) Kullanımı |
| **Maliyet** | **Ücretsiz (Açık Kaynak)** |

---

## ⚠️ Kritik Tespit ve Güncel Durum (Haziran 2026)

Twikit, X'in kriptografik imza katmanı olan `ClientTransaction` özelliğini bypass etmek için `xClientTransaction` kütüphanesini kullanır. X'in web ön ucunda yaptığı son şifreleme değişikliklerinden dolayı twikit şu hatayı üretmektedir:
```text
Exception: Couldn't get KEY_BYTE indices
```
Bu durum, kütüphanenin X'in koruma duvarını aşamadığı anlamına gelir. Bu yüzden **twikit şu an için doğrudan çalışmamaktadır**.

---

## 🛠️ Çalışma Prensibi

Oturum başlatmak için `set_cookies()` veya `load_cookies()` yöntemlerini kullanır. İsteklerin başına imza (token) eklemek için arka planda X'in anlık Javascript dosyalarını analiz etmeye çalışır.

---

## 🚀 Yetenekler ve Kapsam

*   **Profil Detayları (`get_user_by_screen_name`):** Kullanıcı adı üzerinden profil detaylarını çekme.
*   **Takipçiler (`get_user_followers`):** Hedef kullanıcının takipçi listesini asenkron sayfalama ile çekme.
*   **Takip Edilenler (`get_user_following`):** Takip ettiği kişilerin listesi.
*   **Profil Tweetleri (`get_user_tweets`):** Bir kullanıcının zaman tünelindeki tweetleri (Replies, Media, Likes alt tipleriyle birlikte) çekme.
*   **Tweet Arama (`search_tweet`):** `'Top'` (Popüler) veya `'Latest'` (Son) filtreleriyle tweet araması.
*   **Excel Çıktısı (Raporlama):** Toplanan verileri veya hata oluştuğunda hata raporunu `twikit/twikit_results.xlsx` dosyasına yazar.

---

## 💻 Kurulum ve Test Rehberi

### 1. Bağımlılıkları Yükleme
```bash
pip install -r twikit/requirements.txt
```

### 2. Test Scriptini Çalıştırma
```bash
python twikit/example.py
```

* X şifreleme mekanizmasındaki değişikliklerden dolayı, çalışma esnasında oluşan hata otomatik olarak yakalanır ve `twikit/twikit_results.xlsx` dosyasındaki ilk sekmeye **"HATA RAPORU"** olarak kaydedilir.
