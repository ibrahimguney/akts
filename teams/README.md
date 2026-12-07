# Microsoft Teams entegrasyon taslağı

Bu klasör, AKTS Defteri'ni mevcut Teams sınıfına kanal sekmesi olarak eklemek için başlangıç noktasıdır. Henüz Teams'e yüklenebilir bir paket veya çalışan kimlik doğrulama içermez; `manifest.template.json` içindeki örnek değerler gerçek tenant ve barındırma bilgileriyle değiştirilmelidir.

## Bu sınıf için hedeflenen kullanım

- Teams'teki `TEAMS-AKTS KULLANIMI` ekibine, tercihen `Genel` kanalında AKTS Defteri sekmesi eklenir.
- `Sınıf çalışması > AKTS KULLANIMI` içindeki mevcut Excel hesaplayıcı ve seminer dosyaları öğrenme materyali olarak kalır; uygulama bunları değiştirmez.
- Entra ID ile oturum açan öğretim elemanı ve öğrenci tanınır. Microsoft Graph üzerinden sekmenin bağlı olduğu ekip ve gerekli üyelik bilgisi alınır.
- Ders defterleri `tenantId` ve `teamId` ile merkezi depoda tutulur. Ekip üyeliği sunucu tarafında doğrulanır; tarayıcıdaki `localStorage` ortak kayıt deposu olarak kullanılmaz.

## Yapılandırma ön koşulları

1. AKTS Defteri'ni Teams'in gömebileceği, HTTPS kullanan bir adreste yayımlayın.
2. Microsoft Entra ID'de tek kuruluş tenant'ı için bir uygulama kaydı oluşturun. İstemci kimliği, Application ID URI, SSO kapsamı ve yönlendirme adresini yayımlanan alan adına göre ayarlayın.
3. Ekip üyelerini okumak için gereken en dar Microsoft Graph **delegated** izinlerini belirleyin. `User.Read`, `Team.ReadBasic.All` ve `TeamMember.Read.All` muhtemel başlangıç noktalarıdır; tenant yöneticisinin onayı gerekebilir. İzinleri onay almadan genişletmeyin.
4. `manifest.template.json` dosyasını kopyalayıp gerçek app ID, Entra istemci kimliği, alan adı ve uygulama URL'leriyle doldurun. Teams yapılandırma sayfası, gizlilik/kullanım koşulları sayfaları ve `color.png` / `outline.png` ikonlarını pakete ekleyin.
5. Backend, Teams SSO belirtecini doğrulamalı ve Graph çağrılarını sunucu tarafında yapmalıdır. İstemci sırrı veya Graph erişim belirteci tarayıcı koduna konmamalıdır. Veritabanı kayıtları tenant ve ekip sınırlarıyla yetkilendirilmelidir.
6. Teams yöneticisi uygulamayı tenant'a yükleyip gerekli izinleri onayladıktan sonra sekmeyi ilgili ekibe ekleyebilir.

## İlk sürümün sınırı

Bu aşamada Class Notebook, Classwork dosyaları veya öğrenci anketi otomatik okunmaz/yazılmaz. Dosyalar Teams/SharePoint'te kalır ve uygulamadan bağlantı verilebilir. Dosya içe aktarma ya da Class Notebook senkronizasyonu ayrı izinler ve kapsam kararı gerektirir. Gerçek ekip üyeliği ve ortak veri kaydı, Entra yapılandırması ile backend tamamlanana kadar etkin değildir.
