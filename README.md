# AKTS Defteri

AKTS Defteri, öğretim elemanlarının ekipler içinde ders defterleri oluşturup dönemlik öğrenci iş yükünü kaydetmesi ve iş yükünden tahmini AKTS hesabını uygulamalı öğrenmesi için hazırlanmış bağımsız bir web uygulaması prototipidir.

## Kullanım

`index.html` dosyasını güncel bir tarayıcıda açın. Bir ekip oluşturun, o ekibe ders defteri ekleyin ve etkinliklerin haftalık saatleriyle tekrar sayısını girin. Uygulama dönemlik toplamı ve tahmini AKTS'yi anında hesaplar. “Hesaplama alıştırması” sekmesinde örnek bir soruyu deneyebilirsiniz.

Hesaplama, **toplam dönemlik öğrenci iş yükü saati ÷ saat/AKTS** formülünü kullanır. Ders defterindeki dönüşüm değerini kurumunuzun kabul ettiği değere göre ayarlayın; gösterilen AKTS tahmindir ve kurumun onay sürecinin yerini tutmaz.

## Veri saklama ve kapsam

Bu ilk prototip verileri yalnızca açık olan tarayıcının `localStorage` alanında saklar. Veriler başka öğretim elemanlarıyla paylaşılmaz ve farklı cihazlar arasında eşitlenmez. Gerçek ekip kullanımı için kimlik doğrulama, merkezi veritabanı ve rol/yetki yönetimi eklenmelidir.

## Microsoft Teams entegrasyonu

Teams sekme paketi ve kurulum adımları için [`teams/README.md`](teams/README.md) dosyasına bakın. Sekme, Teams kanal bağlamını kullanarak defterleri ekip başına tarayıcıda ayırır. Ekip üyeleriyle ortak kayıt veya Microsoft Graph üye eşitlemesi henüz yoktur.
