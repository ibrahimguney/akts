# Microsoft Teams entegrasyon taslağı

Bu klasör, AKTS Defteri'ni mevcut Teams sınıfına kanal sekmesi olarak eklemek için paket içeriğini barındırır. `manifest.json` içindeki hedef GitHub Pages adresi bu prototip içindir. Teams'e yüklemek için manifest ve ikon dosyalarını arşivleyin.

## Bu sınıf için hedeflenen kullanım

- Teams'teki `TEAMS-AKTS KULLANIMI` ekibine, tercihen `Genel` kanalında AKTS Defteri sekmesi eklenir.
- `Sınıf çalışması > AKTS KULLANIMI` içindeki mevcut Excel hesaplayıcı ve seminer dosyaları öğrenme materyali olarak kalır; uygulama bunları değiştirmez.
- Sekme, Teams JavaScript SDK ile açıldığı kanalın ekip bağlamını alır ve tarayıcıdaki yerel kayıtları ekip bazında ayırır. Bu, üyeleri tanıma veya sunucu tarafında üyelik doğrulaması değildir.
- Ders defterleri şimdilik yalnızca kullanıcının tarayıcısında kalır. Ekip arkadaşları arasında paylaşım için merkezi backend ve veritabanı gerekir.

## Yapılandırma ön koşulları

1. `https://ibrahimguney.github.io/akts/` adresinin kurum Teams istemcisinden açılabildiğini doğrulayın.
2. [`akts-defteri-teams.zip`](akts-defteri-teams.zip) paketini indirin. ZIP, `manifest.json` ve gerekli ikonları içerir.
3. Teams'te **Uygulamaları yönet > Uygulama yükle** yoluyla ZIP'i yükleyin. Kurumun özel uygulama yükleme politikası engellerse Teams yöneticisine başvurun.
4. `TEAMS-AKTS KULLANIMI` ekibinde, tercihen `Genel` kanalında **+ > AKTS Defteri** ile sekmeyi ekleyin.

## Kullanıcı ve ortak kayıt entegrasyonu

Gerçek Entra oturumu, Microsoft Graph ekip/üye erişimi ve ortak kayıt için üniversite yöneticisinin Entra uygulama kaydı ve en az ayrıcalıklı Graph delegated izinlerini onaylaması gerekir. Ardından SSO belirtecini doğrulayan backend ve merkezi veritabanı kurulmalıdır. Uygulama sırrı ya da Graph erişim belirteci tarayıcıya konmamalıdır. Bu altyapı şu an mevcut değildir.

## İlk sürümün sınırı

Bu aşamada Class Notebook, Classwork dosyaları veya öğrenci anketi otomatik okunmaz/yazılmaz. Dosyalar Teams/SharePoint'te kalır ve uygulamadan bağlantı verilebilir. Dosya içe aktarma ya da Class Notebook senkronizasyonu ayrı izinler ve kapsam kararı gerektirir.
