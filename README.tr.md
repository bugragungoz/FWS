> [!WARNING]
> **2. sürüm henüz gerçek programlarla denenmedi.** Windows'ta otomatik testlerden geçti, ama Adobe, MATLAB ve
> diğerlerinin yerine örnek dosyalarla. Önce hiçbir şeyi değiştirmeyen dry run'ı çalıştırın, engelledikten sonra da
> ihtiyacınız olan özelliklerin çalıştığına bakın. Bir şey çalışmazsa Unblock ile geri alın ve bir issue açın.

<p align="center">
  <img src="assets/icon.svg" width="96" alt="FWS logosu: duvarda duran yeşil bir ok">
</p>

<h1 align="center">FWS</h1>
<p align="center"><b>Windows için güvenlik duvarı scriptleri</b> - bilgisayarınızdaki bir programın internete çıkışını kesin, istediğinizde temizce geri alın.</p>

<p align="center">
  <a href="README.md">English</a> |
  <b>Türkçe</b>
</p>

<p align="center"><a href="https://github.com/bugragungoz/FWS/archive/refs/heads/main.zip"><b>İndir</b></a> · <a href="docs/MANUAL.tr.md">Kullanım kılavuzu</a> · <a href="CHANGELOG.md">Değişiklikler</a></p>

![FWS: araç listesi, Altium Designer ve MATLAB için kurallar eklenmiş](docs/screenshot-launcher.png)

FWS bir programın `.exe` dosyalarını bulur ve Windows Güvenlik Duvarı'nda engeller; telemetriye, arka plan
güncellemelerine ve istemediğiniz diğer trafiğe karşı. On mühendislik ve tasarım programı için hazır ayarı, geri kalanlar
için de bir genel aracı var. Windows 10 ve 11'de, yalnızca Windows Güvenlik Duvarı açıkken çalışır.

## Özellikler

- **On hazır araç:** [Adobe](AdobeBlocker/README.md), [Altium Designer](AltiumBlocker/README.md), [ANSYS](AnsysBlocker/README.md), [Cadence](CadenceBlocker/README.md), [MATLAB](MatlabBlocker/README.md), [MultiSim](MultiSimBlocker/README.md), [PLECS](PlecsBlocker/README.md), [Proteus](ProteusBlocker/README.md), [PSIM](PsimBlocker/README.md) ve [SketchUp](SketchUpBlocker/README.md) (sayfaları İngilizce).
- **Diğer programlar:** seçtiğiniz klasörü engelleyen [genel araç](AppInternetBlocker/README.md).
- **Dry run:** neyin engelleneceğini listeler, hiçbir şeyi değiştirmez.
- **Unblock:** yalnızca aracın eklediklerini siler; kendi hosts girdileriniz kalır.
- **Rollback:** yedeği kullanarak son engellemeden önceki duruma döner.
- **İstisnalar:** Altium'da parça arama ve giriş çalışır; ANSYS ve Cadence aynı bilgisayardaki lisans sunucusuna ulaşır.
- **Aynı anda birden çok sürüm:** kurulu her sürüm bulunur, dosya adları aynı olsa bile.
- **Hosts dosyası ve IP aralıkları:** bazı araçlar kullanır, bütün bilgisayarı etkiler; [ne demek olduğu](docs/MANUAL.tr.md#6-sınırlar).
- **Soru sormadan:** `-Mode` ve `-Force` ile araç başka bir scriptten çalıştırılır.

![MATLAB'in listeden engellenmesi, 22 kural eklenene kadar](docs/demo-block.gif)

| Dry run: ne açık kalıyor, ne engelleniyor | Unblock: kurallar ve hosts girdileri silindi |
|---|---|
| ![Altium aracının dry run'ı](docs/screenshot-dry-run.png) | ![MATLAB aracında Unblock](docs/screenshot-unblock.png) |

## Kurulum

1. Zip dosyasını [indirin](https://github.com/bugragungoz/FWS/archive/refs/heads/main.zip) ve **klasörün tamamını** açın. Tek bir script kendi başına çalışmaz.
2. PowerShell'i bu klasörde **yönetici olarak** açın. Windows'la gelen Windows PowerShell 5.1 yeterli.
3. Yalnızca bu pencere için scriptlere izin verin: `Set-ExecutionPolicy Bypass -Scope Process -Force`
4. Listeyi `.\FWS.ps1` ile başlatın, programı seçin ve dry run ile başlayın.

## Nasıl yapıldı

İlk sürümler Claude Sonnet 4.5 ve Gemini 2.5 Pro ile, ortak çekirdek ve testler Claude Code ile yazıldı. Engellenen
IP aralıklarının bazıları [başkalarına ait](docs/MANUAL.tr.md#ip-aralıkları). Kendi bilgisayarınızda yasal
kullanım içindir, yazılım lisanslarını aşmak için değildir. Burada adı geçen üreticilerle bir bağı yoktur.

## Lisans

[MIT](LICENSE)
