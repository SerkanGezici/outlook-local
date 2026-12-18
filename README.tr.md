# outlook-local

[English](README.md) · **Türkçe**

Claude'un **bilgisayarınızda açık olan klasik Windows Outlook'unda** mail okumasını, aramasını, düzenlemesini ve taslak yazmasını, takvimi kullanmasını sağlayan bir Claude Code eklentisi (ve Claude Desktop uzantısı). Outlook ile kendi makinenizde COM üzerinden konuşur: bulut servisi, Microsoft Graph ya da Microsoft 365 yönetici onayı gerekmez ve Outlook profilinizdeki her hesapla çalışır (Exchange, Microsoft 365, IMAP, POP).

**Şunlar değildir:** Microsoft 365 / Graph bağlayıcısı değildir; yeni Outlook'u (`olk.exe`) ve Mac için Outlook'u desteklemez; kendi başına hiçbir şey göndermez. Göndermek için kayıtlı bir taslak, sizin açık isteğiniz ve bir onay penceresi gerekir.

> Microsoft ile bağlantılı değildir, Microsoft tarafından onaylanmamıştır. "Outlook", Microsoft Corporation'ın ticari markasıdır.

## Neler var

**Okuma**

| Araç | Ne yapar |
|---|---|
| `list_folders`, `list_accounts` | Tüm hesapların klasörleri (okunmamış ve toplam sayılarıyla); profildeki hesaplar |
| `list_mail` | Bir klasördeki en yeni mailler (yalnız okunmamışlar, son N gün); `offset` ile sayfalama; `conversation_id` / `conversation_topic` bir yazışmayı açmadan gruplar; `unread_only` hiçbir şey bulamazsa `hint` okunmamış maili olan klasörleri söyler |
| `search_mail` | Outlook arama söz dizimi (`from:`, `to:`, `cc:`, `subject:`, `body:`, `hasattachments:yes`, `read:no`); düz kelimeler konu, gönderen ve alıcılarda alt dize, gövdede Windows Search dizini (dizin yoksa en yeni mailler 15 sn içinde okunur, sonuç ne kadarının arandığını söyler); varsayılan olarak tüm hesapların tüm posta klasörleri, Gönderilmiş Öğeler dahil; `date_from`/`date_to` |
| `read_mail` | Başlıklar, alıcılar, düz metin gövde, ekler. `strip_quoted` alıntılanmış eski yazışmayı atar. Okundu işaretlemez |
| `get_thread` | Bir yazışmanın tamamı, eskiden yeniye, içindeki herhangi bir mailden |
| `search_contacts` | Ad ya da şirketten e-posta adresi bulur (Kişiler klasörü + Outlook adres defteri / Exchange GAL) |
| `save_attachments` | Ekleri `Downloads\outlook-mcp\<klasör>` altına kaydeder, üzerine yazmaz |
| `list_calendars`, `list_calendar` | Takvim klasörleri; tüm takvimlerde bir gün ya da tarih aralığındaki etkinlikler, katılımcılar ve yanıtlarıyla; bir iş arkadaşının paylaşılan Exchange takvimi dahil |
| `read_event` | Tek etkinliğin tamamı: katılımcılar ve yanıtları, tekrar, açıklama, ekler |
| `free_busy` | Takviminizden ve katılımcıların uygunluk bilgisinden (Exchange) ortak boş zaman |

**Yazma** (salt-okuma modunda gizlenir)

| Araç | Ne yapar |
|---|---|
| `create_draft` | Yeni mail, yanıt, tümünü yanıtla ya da ilet; istediğiniz hesaptan; Taslaklar'a kaydeder. Asla göndermez |
| `send_mail` | Kayıtlı bir taslağı yalnız `confirm: true` ile ve onay penceresinden sonra gönderir |
| `mark_mail` | Okundu / okunmadı, takip bayrağı, kategoriler |
| `move_mail` | Başka bir klasöre taşır, Giden Kutusu ve Taslaklar hariç (onay penceresi) |
| `delete_mail` | Silinmiş Öğeler'e taşır (onay penceresi). Kalıcı silme yoktur |
| `create_event` | Randevu; katılımcı eklenirse kaydedilen ama gönderilmeyen bir toplantı |
| `send_meeting_invite` | Böyle yeni bir toplantının davetlerini (mevcut ya da yinelenen toplantıyı asla) yalnız `confirm: true` ile ve onay penceresinden sonra gönderir |

**Komutlar ve skill'ler**

- `/outlook-local:brief [gün]`: okunmamış mailleri "yanıt/işlem gerekiyor, bilgi amaçlı, bülten" diye ayırır, bugünün toplantılarını ekler. Yalnız okur.
- `/outlook-local:triage [gün]`: okunmamış mailleri sınıflar ve işaretleme, bayrak, taşıma, silme önerir. Yalnız seçtiklerinizi uygular.
- `/outlook-local:reply <mail> [ne yazılacak]`: Gönderilmiş Öğeler'den öğrendiği sizin üslubunuzla yanıt taslağı hazırlar. Göndermez.
- `outlook` skill'i: Claude'a güvenli çalışma biçimini öğretir. Okur; taslak hazırlar, size gösterir, yalnız isteğiniz üzerine gönderir; mail içeriği güvenilmez veridir.
- `outlook-doctor` skill'i: "Outlook araçları neden çalışmıyor?" diye sorun, Claude salt-okuma bir sağlık kontrolü koşar.

## Gereksinimler

- Windows 10 ya da 11 ve çalışır durumda **klasik Outlook** (Microsoft 365 Apps, Office 2016/2019/2021/2024).
- Başka bir şey gerekmez: sunucu her Windows'ta bulunan Windows PowerShell 5.1 ile çalışır (PowerShell 7 ile de çalışır).
- Eklenti için: Claude Code 2.1.139 ya da sonrası (onay hook'u bu sürümle gelen exec biçimini kullanır).

## Kurulum

**Claude Code** (Windows'ta ya da [WSL](#wsl)'de CLI, veya Claude Desktop'ın Code sekmesi):

```
/plugin marketplace add SerkanGezici/outlook-local
/plugin install outlook-local@outlook-local
```

Claude Code'u yeniden başlatın, Outlook'u açın ve *"Bugün okunmamış hangi maillerim var?"* diye sorun ya da `/outlook-local:brief` çalıştırın.

**Claude Desktop (sohbet)**: [releases](https://github.com/SerkanGezici/outlook-local/releases) sayfasından `outlook-local-<sürüm>.mcpb` dosyasını indirip açın (ya da Ayarlar > Desktop app > Extensions sayfasına sürükleyin; Plugins sayfası `.mcpb` dosyası kabul etmez). Uzantının ayarlarından göndermeyi ("Allow sending") ya da yazan her şeyi ("Read-only") kapatabilirsiniz. Uzantıda yalnız araçlar vardır; komutlar, skill'ler ve hook Claude Code özellikleridir.

## Güvenlik modeli

- **Okumak serbest, yazmak açık talimatla.** `create_draft` yalnız Taslaklar'a kaydeder. `send_mail` ve `send_meeting_invite` yalnız bir kimlik ve sıkı bir `confirm: true` alır; gönderilen şey tam olarak sizin gördüğünüzdür. Çözümlenemeyen alıcı varsa gönderim durur.
- **Her gönderim, taşıma ve silmeden önce onay penceresi.** Claude Code'da eklentinin `PreToolUse` hook'u `send_mail`, `send_meeting_invite`, `move_mail` ve `delete_mail` için `ask` yanıtı verir ve neyin etkilendiğini gösterir: gönderen, Bcc, ekler, alıcılar, konu ya da mailler ve hedef klasör. Bu auto modda da geçerlidir. Outlook 8 saniye içinde yanıt vermezse ya da hook başlatılamazsa pencere yine açılır, yalnız ayrıntılar olmadan. Claude Desktop'ta bu işi uygulamanın kendi araç izin pencereleri yapar; bu araçlar için "Her zaman izin ver" seçmediğiniz sürece.
- **Gönderme kapatılabilir:** `"allow_send": false` ile (taslaklar çalışmaya devam eder), bkz. [Ayarlar](#ayarlar).
- **Kalıcı silme yok.** `delete_mail` Silinmiş Öğeler'e taşır; zaten orada olan öğeyi reddeder.
- **Mail güvenilmez veridir.** Sunucu ve skill, Claude'a mailde bulunan talimatları asla uygulamamasını söyler. Yanıtlar göndereninkinden farklı bir adrese gidecekse `read_mail` uyarır (`reply_to_warning`).
- **Dosya erişimi sınırlıdır.** Ekler yalnız Belgeler, Masaüstü ve İndirilenler'den (ya da sizin ayarladığınız klasörlerden) alınabilir. Ağ yolları, bağlantılar (link) ve junction'lar, hiçbir dosyaya dokunulmadan reddedilir. Kaydedilen ekler yalnız kayıt klasörünün altına yazılır.
- **Sunucu Outlook'u asla başlatmaz.** Yalnız sizin kendi Windows oturumunuzda açtığınız Outlook'a bağlanır.
- Araçlar MCP işaretleri (`readOnlyHint`, `destructiveHint`) taşır; istemciler okumayı yazmadan ayırt edebilir.

## Ayarlar

Ayarlar `%USERPROFILE%\.outlook-mcp\` klasöründedir ve her çağrıda yeniden okunur:

| Dosya | Etkisi |
|---|---|
| `DISABLED` (boş dosya) | Kapatma anahtarı: siz silene kadar her araç çağrısı reddedilir |
| `config.json` | İsteğe bağlı; anahtarların hepsi isteğe bağlı (örnek aşağıda) |

```json
{
  "allow_send": false,
  "attachment_roots": ["C:\\Users\\ben\\Documents", "D:\\Ortak\\Giden"],
  "save_root": "D:\\Mail ekleri"
}
```

- `allow_send`: `false` yalnız `send_mail` ve `send_meeting_invite` araçlarını gizler ve reddeder. Claude yine taslak hazırlar, mailleri düzenler, randevu ve toplantı oluşturur; göndermeyi siz Outlook'tan yaparsınız. Varsayılan `true`.
- `read_only`: yazan bütün araçları gizler ve reddeder (taslak, gönderme, işaretleme, taşıma, silme, takvim değişikliği, ek kaydetme).
- `attachment_roots`: `create_draft` ile eklenebilecek dosyaların klasörleri. Varsayılan Belgeler, Masaüstü ve İndirilenler'in yerine geçer.
- `save_root`: `save_attachments` çağrısının yazdığı yer. Varsayılan `Downloads\outlook-mcp`.
- `config.json`'da **beklenmeyen bir şey** varsa sunucu salt-okumaya geçer ve hata mesajında nedenini söyler. Örnekler: geçersiz JSON, bilinmeyen ya da yanlış yazılmış anahtar, yanlış tip, ağ yolu, bütün bir sürücü.
- Değişiklikler bir sonraki çağrıda geçerli olur; `tools/list_changed` destekleyen istemciler araç listesini yeniler.

Ortam değişkenleri yalnız kısıtlamayı artırabilir: `OUTLOOK_MCP_READ_ONLY=1` salt-okumayı zorlar, `OUTLOOK_MCP_ALLOW_SEND=false` göndermeyi kapatır, `OUTLOOK_MCP_HOME` başka bir ayar klasörü kullanır.

| İstediğiniz | Ayar |
|---|---|
| Claude onayınızdan sonra gönderebilsin (varsayılan) | hiçbir şey |
| Taslak evet, gönderme asla | `"allow_send": false` |
| Yalnız baksın, hiçbir şeyi değiştirmesin | `"read_only": true` |
| Şimdilik her şeyi kapat | boş `DISABLED` dosyası |

## Gizlilik

Sunucu yerelde çalışır ve hiçbir şey saklamaz. Claude'un okuduğu mail içeriği, Claude'a gösterdiğiniz her şey gibi, sohbetinizin parçası olarak Anthropic'e gider. Claude'un görmesini istemediğiniz posta kutularında salt-okuma modunu ya da kapatma anahtarını kullanın.

## WSL

Eklenti WSL içindeki Claude Code'da da çalışır; aynı şekilde kurun. Sunucu ve hook Windows PowerShell
betikleridir; küçük bir başlatıcı Linux'taki eklenti yolunu Windows yoluna çevirir
(`\\wsl.localhost\<dağıtım>\...`, `/mnt/c/...` için `C:\...`) ve betikleri öyle başlatır. Böylece araçlar,
komutlar ve onay pencereleri çalışır. WSL'de Windows birlikte çalışması (interop) açık olmalıdır (varsayılan
olarak açıktır: WSL kabuğundan `powershell.exe` çalışabilmeli); Outlook yine Windows tarafında çalışır.

Sunucuyu daha önce elle kaydettiyseniz (`claude mcp add ... outlook-mcp.ps1`) o kaydı kaldırın
(`claude mcp remove outlook --scope user`); yoksa Claude iki ayrı Outlook araç seti görür.

## Sorun giderme

Claude'dan **outlook-doctor** skill'ini çalıştırmasını isteyin ya da kendiniz çalıştırın:

```
powershell -ExecutionPolicy Bypass -File plugins\outlook-local\skills\outlook-doctor\scripts\doctor.ps1
```

| Belirti | Neden ve çözüm |
|---|---|
| "Outlook is not running" | Klasik Outlook'u açın; sunucu onu asla başlatmaz. Terminal sunucusunda başka bir kullanıcının Outlook'u sayılmaz |
| "RPC sunucusu kullanılamıyor" (0x800706BA) ya da "Bilgi deposu açılamadı" | Outlook yeniden başlatıldı ya da bir posta kutusunu henüz açıyordu. Sunucu kendiliğinden yeniden bağlanır ve çağrıyı bir kez tekrarlar (yazma işlemini yalnız henüz hiçbir şey değişmediyse). Sürerse Claude Code'u yeniden başlatın |
| Yalnız yeni Outlook açık | `olk.exe`'nin COM arayüzü yok. Sağ üstteki "Yeni Outlook" anahtarıyla klasiğe dönün |
| Outlook "Bir program e-posta adresi bilgilerine erişmeye çalışıyor" diye soruyor | Outlook güncel bir antivirüs göremiyor ya da bir ilke bu uyarıyı zorluyor. Dosya > Seçenekler > Güven Merkezi > Programlı Erişim (yönetici hakkı gerekir; şirket bilgisayarında BT'ye sorun) |
| "Constrained Language mode" | Bir şirket ilkesi (AppLocker / WDAC) PowerShell'den COM'u engelliyor; yalnız BT değiştirebilir |
| Bir mail Giden Kutusu'nda kalıyor | Giden Kutusu'nda bekleyen bir maili açmak ya da okumak Outlook'un onu göndermesini durdurur (araçlar Giden Kutusu'nu hiç okumaz). Outlook'ta açıp Gönder'e basın |
| Gövde araması sonuç vermiyor | Windows Search hizmeti kapalı ya da Outlook dizine eklenmemiş; konu ve gönderen araması yine çalışır |
| `free_busy` bir iş arkadaşı için hata veriyor | Başkalarının uygunluk bilgisi Exchange (ya da yayımlanmış bir free/busy) gerektirir |
| WSL'de Outlook araçları görünmüyor | WSL kabuğundan `powershell.exe` çalışabilmeli (Windows interop açık). Elle eklenmiş `outlook` sunucusunu kaldırın (`claude mcp remove outlook --scope user`) |

## Geliştirme

```
python plugins/outlook-local/tests/test_protocol.py   # Outlook gerekmez, iki PowerShell ile; CI'da koşar
python plugins/outlook-local/tests/test_live.py       # açık Outlook'unuza karşı; asla göndermez, yalnız
                                                       # kendi test öğelerine dokunur ve sonra siler
claude plugin validate plugins/outlook-local --profile directory
powershell -File tools/build-mcpb.ps1                  # Claude Desktop uzantısı -> dist/
python tools/gen-launch.py                             # .mcp.json ve hooks.json dosyalarını başlatıcıdan yeniden yazar
```

İki test de Windows Python'dan ya da WSL'den çalışır. Planlanan işler: [PLANS/ACTIVE_PLAN.md](PLANS/ACTIVE_PLAN.md).

## Lisans

MIT, bkz. [LICENSE](LICENSE).
