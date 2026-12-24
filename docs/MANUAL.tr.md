# FWS kullanım kılavuzu

Bir program nasıl engellenir, nasıl geri alınır, bir şey çalışmadığında neye bakılır. Kurulum
[README'de](../README.tr.md#kurulum). Araçların arayüzü İngilizcedir; mod adları burada da öyle yazılmıştır.

[English manual](MANUAL.md)

**İçindekiler**

1. [Liste](#1-liste)
2. [Dört mod](#2-dört-mod)
3. [Hangi araç neyi engeller](#3-hangi-araç-neyi-engeller)
4. [Soru sormadan çalıştırma](#4-soru-sormadan-çalıştırma)
5. [Araçların yazdığı dosyalar](#5-araçların-yazdığı-dosyalar)
6. [Sınırlar](#6-sınırlar)
7. [Sorun giderme](#7-sorun-giderme)

## 1. Liste

`.\FWS.ps1` her aracı, bu bilgisayardaki kural sayısıyla gösterir ve seçtiğinizi başlatır. `.\FWS.ps1 -List` listeyi
yazıp kapanır. Araçlar tek tek de başlatılabilir, örneğin `.\MatlabBlocker\MatlabBlocker.ps1`.

PSIM aracının menüsü yoktur, hemen engeller. Diğer programlar için olan araç yalnızca kendi menüsünden çalışır.

## 2. Dört mod

| Mod | Ne yapar |
|---|---|
| Block | Mevcut durumu yedekler, sonra kuralları, hosts girdilerini ve IP kurallarını ekler. |
| DryRun | Block'un ne yapacağını gösterir. |
| Unblock | Bu aracın kurallarını ve hosts girdilerini siler, devre dışı bıraktığı servisleri yeniden etkinleştirir. |
| Rollback | Yedeği kullanarak son Block'tan önceki duruma döner. |

Araçlar önce `I ACCEPT` yazmanızı ister. Çoğu sistem geri yükleme noktasını da sorar.

Program güncellenince Block'u yeniden çalıştırın: yalnızca yeni olanlar eklenir.

## 3. Hangi araç neyi engeller

| Araç | Güvenlik duvarı | Alan adı | IP aralığı | Erişilebilir kalan |
|---|---|---|---|---|
| [Adobe](../AdobeBlocker/README.md) | gelen + giden | 28 | 3 | |
| [Altium Designer](../AltiumBlocker/README.md) | gelen + giden | 11 | | parça arama, kütüphaneler, giriş |
| [ANSYS](../AnsysBlocker/README.md) | gelen + giden | | | `127.0.0.1` |
| [Cadence, OrCAD, PSpice](../CadenceBlocker/README.md) | giden | | | `127.0.0.1` |
| [MATLAB](../MatlabBlocker/README.md) | gelen + giden | 42 | 3 | |
| [NI MultiSim](../MultiSimBlocker/README.md) | gelen + giden | 29 | 2 | |
| [PLECS](../PlecsBlocker/README.md) | gelen + giden | | | |
| [Proteus](../ProteusBlocker/README.md) | gelen + giden | 51 | 3 | |
| [PSIM](../PsimBlocker/README.md) | gelen + giden | | | |
| [SketchUp](../SketchUpBlocker/README.md) | gelen + giden | 54 | | |
| [Diğer programlar](../AppInternetBlocker/README.md) | gelen + giden | | | hariç tuttuğunuz dosya adları |

Taranan klasörler her aracın kendi sayfasında.

## 4. Soru sormadan çalıştırma

```powershell
.\MatlabBlocker\MatlabBlocker.ps1 -Mode DryRun -Force
.\MatlabBlocker\MatlabBlocker.ps1 -Mode Block -Force
```

`-Force` hiçbir şey sormaz, var olan kuralları korur ve servislere dokunmaz. Çıkış kodu başarıda 0, bir hata olduğunda ya
da program bulunamadığında 1'dir.

## 5. Araçların yazdığı dosyalar

- `<Araç>_Logs`: her çalıştırmanın logu ve raporu.
- `<Araç>_Backups`: her Block'tan önceki kurallar, Rollback için.
- Hosts dosyasının yanında `hosts.backup_<zaman>`: her değişiklikten önceki kopya.

## 6. Sınırlar

- **Alan adları ve IP aralıkları bütün bilgisayarda engellenir.** MATLAB'i engelledikten sonra `mathworks.com` tarayıcıda
  da açılmaz.
- **Engelleme lisansı bozabilir.** Alan adı listelerinde lisans ve hesap sunucuları da var. İnternete çıkması gereken
  abonelik ya da ağ lisansı, engel kaldırılana kadar çalışmaz.
- **Kurallar Windows Güvenlik Duvarı'na bağlıdır.** Kapalıysa araçlar uyarır.
- **2. sürümden önceki yedekler geri yüklenemez,** çünkü içlerinde programların yolu yok. Unblock çalışır.

### IP aralıkları

Herkese açık kayıtlardaki sahipleri; her aralığın ilk adresine Aralık 2026'da bakıldı:

| Araç | Aralık | Kayıtlı sahibi |
|---|---|---|
| Adobe | `130.248.0.0/16` | Adobe (aralığın ilk kısmı) |
| Adobe | `192.150.0.0/16` | birçok sahip, ilki Etheric Networks |
| Adobe | `193.104.215.0/24` | Adobe |
| MATLAB | `144.212.0.0/16` | MathWorks |
| MATLAB | `18.101.0.0/16` | Amazon veri merkezi, İspanya |
| MATLAB | `199.115.0.0/16` | birçok sahip, ilki Avista |
| MultiSim | `129.170.0.0/16` | Dartmouth College |
| MultiSim | `129.171.0.0/16` | University of Miami |
| Proteus | `195.8.215.0/24` | Dailymotion |
| Proteus | `213.249.225.0/24` | KCOM |
| Proteus | `82.132.0.0/16` | birçok sahip, ilki CARNET |

## 7. Sorun giderme

- **Bir site açılmıyor:** araç scriptindeki `Domains` listesinden alan adını ya da `IPRanges` listesinden aralığı silin, sonra
  Unblock ve yeniden Block çalıştırın. Site hemen açılsın istiyorsanız önce Unblock.
- **Hiçbir şey bulunamadı:** menü sizden bir klasör ister. `-Force` ile sormaz.
- **İlk tarama dakikalar sürüyor:** ANSYS, Cadence, PLECS ve PSIM araçları bütün program klasörlerinde ad arar.
- **"Running scripts is disabled" hatası:** kurulumdaki `Set-ExecutionPolicy` satırını yeniden çalıştırın. Tek pencere için
  geçerlidir.
- **`FwsCore.psm1` bulunamadı:** script klasörden dışarı kopyalanmış. Zip'in tamamını açın.
