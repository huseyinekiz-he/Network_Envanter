# Network Envanter v1.0.0

## Cisco, Nexus, Arista ve EXOS ağlarını SSH ile (yalnızca okuma) tarayıp Excel envanteri ve etkileşimli topoloji haritası üreten Python aracı. Geliştirme sürecinde yapay zekâ asistanından (Claude) yararlandım; kodu ve testleri kendim gözden geçirdim ve yaklaşık 600 network'lü v 5000 cihazlı kapalı ağda kullanılıyorum. Tüm ağı taraması yaklaşık 1 saat sürmektedir. 

## Cisco IOS/IOS-XE, Nexus (NX-OS), Arista EOS ve Extreme EXOS cihazlarından **SSH ile yalnızca okuma yaparak** envanter ve topoloji çıkaran bir Python aracı. Yüzlerce network'ü tek seferde tarar; her grup için bir Excel ve etkileşimli HTML harita, hepsi için de birleşik bir "Tüm Envanter" dosyası üretir.

## Neden?
Envanter tabloları çoğunlukla elle tutulur ve çabuk eskir. Bu araç ağı tarar, güncel durumu çıkarır ve önceki taramayla karşılaştırır. Benzer özellikte yazılım yok veya ücretli.

## Neler yapar
- **Envanter:** model, seri no, yazılım sürümü, uptime, toplam / kullanılan port sayısı, RADIUS / TACACS+ sunucuları, çoklu MAC'li access portlar 
- **Derinlik (Cisco):** stack üyeleri ve rolleri, modül / SFP / güç kaynağı, port-channel (üye sağlığıyla), VLAN
- **Topoloji haritası:** CDP / LLDP'den çıkarılır; tek dosyalık, internetsiz açılan HTML. Hiyerarşik düzen, arama, filtre
- **Değişim takibi:** yeni / kaybolan cihaz ve bağlantı, model veya sürüm değişimi, yeniden başlatma
- **Şeffaflık:** çalışmayan komutlar sessizce yutulmaz; her cihaz için "Eksik Veri" listesi
- **Düzen:** her tarama kendi tarihli klasörüne yazılır; günlük dosyası, birleşik Excel

## Nasıl çalışır
1. `networks.txt`'deki CIDR'ler etiketle gruplanır, SSH portu açık IP'ler bulunur.
2. Credential'larla bağlanılır; cihaz türü `show version` çıktısından tanınır.
3. Yalnızca okuma komutları çalıştırılır; çıktılar ayrıştırılır.
4. Komşuluk bilgisinden topoloji kurulur; sonuçlar Excel ve HTML olarak yazılır.

## Güvenlik ve sorumlu kullanım
Cihaza yazmaz (yalnızca `show` / `display` komutları). Port taraması yaptığından **yalnızca yetkili olduğunuz ağlarda** kullanın. Şifreyi dosyada tutmak yerine `--sifre-sor` veya ortam değişkenlerini, mümkünse salt okunur bir hesap kullanın.

## Durum ve sınırlamalar
- Juniper Junos ve Huawei VRP desteği **deneysel** (envanter ve port sayısı; komşuluk yok). HP/Aruba ve Fortinet henüz yok.
- Yalnızca IPv4 ve SSH. 
- Arayüz Türkçedir.

## Tüm kod "network_envanter.py" dosyası içerisinde mevcuttur. Çalışması için bilgisayarda Python 3.11 ile netmiko>=4.2, openpyxl>=3.1, paramiko<5 kütüphanelerinin ekli olması gerekmektedir 

Kullanım:
  python network_envanter.py
  python network_envanter.py -n networks.txt -c credentials.txt -o cikti_klasoru
  python network_envanter.py --ag "10.5.5.0/24-Kat7_Depo"   (yalnızca bu network; networks.txt okunmaz)

## Network_Envanter klasörü altında yer alan dosyalar derlenmiş (Python 3.11 ile netmiko>=4.2, openpyxl>=3.1, paramiko<5 kurulumuna gerek olmadan) durumdaadır. İnternet veya Kapalı Ağ'da credential ve network bilgileri düzenlenerek kullanılabilir.


## Yeniden Derlemek İstenilirse (internete bağlı Windows bilgisayarda)

Python 3.11 (64-bit) kurulu olmalı. "Add Python to PATH" seçeneği işaretli olsun.
network_envanter.py, network_envanter.spec, build_exe.bat, requirements.txt, networks.txt ve credentials.txt aynı klasörde olsun.
build_exe.bat dosyasına çift tıklayın. Betik paketleri kurar, paramiko'nun 5.x olmadığını doğrular, exe'yi derler ve bitince --kontrol ile sağlık denemesi yapar.
Çıktı dist\network_envanter.exe. Ekranda SHA256 değeri de yazılır, güvenlik biriminize verebilirsiniz.

Bu bilgisayarda da pip'te SSL hatası alırsanız .bat içindeki REM set PIP_TRUSTED_HOST=... satırının başındaki REM'i kaldırın.

Kapalı ağda kullanım
dist klasöründeki network_envanter.exe, networks.txt ve credentials.txt dosyalarını taşıyın, üçü aynı klasörde dursun. Python kurmanız gerekmez. Exe'ye çift tıklarsanız ya da komut satırından çalıştırırsanız:

Çıktılar (Excel, HTML harita) ve geçmiş veritabanı exe'nin yanına yazılır. Önemli bir ayrıntı: tek dosya modunda programın kendi klasörü geçici bir dizindir ve her çıkışta silinir. Betiği bu yüzden exe'nin yanındaki klasörü kullanacak şekilde düzelttim, yoksa geçmiş her çalıştırmada kaybolurdu.
Çift tıklayınca pencere işi bitince kapanmaz, "Çıkmak için Enter'a basın" bekler. Hata mesajları da ekranda kalır. Komut satırından ya da zamanlanmış görevden çalıştırınca beklemez ve doğru çıkış koduyla biter.
networks.txt ve credentials.txt önce geçerli klasörde, yoksa exe'nin yanında aranır. Bu, zamanlanmış görevlerde geçerli klasör System32 olduğunda da çalışması için.

Hüseyin EKİZ
www.linkedin.com/in/huseyinekiz

Lisans: MIT. Ticari amaçlı kullanım için değildir. 

