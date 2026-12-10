# Network_Envanter
Cisco, Nexus, Arista ve EXOS ağlarını SSH ile (yalnızca okuma) tarayıp Excel envanteri ve etkileşimli topoloji haritası üreten Python aracı. 

Cisco IOS/IOS-XE, Nexus (NX-OS), Arista EOS ve Extreme EXOS cihazlarından **SSH ile yalnızca okuma yaparak** envanter ve topoloji çıkaran bir Python aracı. Yüzlerce network'ü tek seferde tarar; her grup için bir Excel ve etkileşimli HTML harita, hepsi için de birleşik bir "Tüm Envanter" dosyası üretir.

Çalışması için bilgisayarda Python 3.11 ile netmiko>=4.2, openpyxl>=3.1, paramiko<5 kütüphanelerinin ekli olması gerekmektedir

Kullanım:
  python network_envanter.py
  python network_envanter.py -n networks.txt -c credentials.txt -o cikti_klasoru
  python network_envanter.py --ag "10.5.5.0/24-Kat7_Depo"   (yalnızca bu network; networks.txt okunmaz)
  
Python 3.11 ile netmiko>=4.2, openpyxl>=3.1, paramiko<5 kütüphanelerini derleyip .exe haline getirerek kurum yapmadan çalışan derleme özelliği debulunmaktadır. İnternet ve on-prem üzerinde kurulum gerektirmeden çalışmaktadır.

Hüseyin EKİZ
www.linkedin.com/in/huseyinekiz

Lisans: MIT. Ticari amaçlı kullanım için değildir. 
