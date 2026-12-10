#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Ağ Envanter Aracı
=================
Desteklenen cihazlar:
  - Cisco IOS / IOS-XE
  - Cisco NX-OS (Nexus)
  - Arista EOS
  - Extreme EXOS (Switch Engine)

Ne yapar?
  1. networks.txt içindeki her network'ü (örn. 10.1.1.0/24) tarar,
     SSH portu (22) açık olan aktif cihazları bulur.
  2. credentials.txt içindeki kullanıcı/şifreleri sırayla dener;
     biri ile bağlanınca diğerlerini denemez.
  3. Cihaz türünü (Cisco / Arista / Extreme) otomatik tespit eder.
  4. Hostname, model, seri no ve komşu switch'leri toplar.
     Komşular: Cisco'da CDP + LLDP, Arista ve Extreme'de LLDP.
  5. Sonucu bir Excel dosyasına yazar.
  6. Komşuluk bilgisinden etkileşimli bir topoloji haritası (HTML) üretir.
     Tarayıcıda açılır, internet gerektirmez.
  7. Komşu keşfi: CDP/LLDP ile görülen ama listede olmayan switch'lere de bağlanır.
  8. Her taramayı kaydeder; bir öncekiyle karşılaştırıp değişiklikleri Excel'e yazar.
  9. RADIUS/TACACS+ sunucu IP'lerini ve durumlarını, access portlardaki çoklu MAC'leri raporlar.
 10. Tüm grupların envanterini tek dosyada toplar: 00_Tum_Envanter_<tarih>.xlsx (Özet + tüm sayfalar).
 11. Envanter derinliği (Cisco IOS/IOS-XE/NX-OS): stack üyeleri ve rolleri, modül/SFP/güç kaynağı, port-channel, VLAN.
     Hızlı tarama için: --derin-yok
 12. DENEYSEL: Juniper Junos ve Huawei VRP (envanter + port sayısı; komşuluk yok). HP/Aruba ve Fortinet için
     --cihaz IP --komut "show ..." --cihaz-tipi SURUCU ile (anonimleştirilmiş) çıktı örneği toplanabilir.

Kullanım:
  python network_envanter.py
  python network_envanter.py -n networks.txt -c credentials.txt -o cikti_klasoru
  python network_envanter.py --ag "10.5.5.0/24-Kat7_Depo"   (yalnızca bu network; networks.txt okunmaz)

networks.txt satırı:  10.1.1.0/24-Kat1_Insan Kaynaklari
  Her etiket ayrı taranır ve kendi dosyalarını üretir:
  Kat1_Insan Kaynaklari_envanter_<tarih>.xlsx  ve  ..._topoloji.html

Çıktı düzeni:
  Her tarama, çıktı klasörünün altında kendi tarihli klasörüne yazılır:
    <çıktı klasörü>/Tarama_2026-12-06_14-30-05/   (tüm Excel ve HTML dosyaları burada toplanır)
  Eski düzen (dosyalar doğrudan çıktı klasörüne) için:  --tarih-klasoru-yok
  Geçmiş veritabanı (envanter_gecmis.db) taramalar arası karşılaştırma için ortaktır; klasöre taşınmaz.

Gereksinimler:
  pip install netmiko openpyxl "paramiko<5"
  Paramiko 5.x eski SHA-1 SSH algoritmalarını kaldırdı; 3560/3750 gibi eski Cisco cihazlar
  için 4.x gerekir. Kapalı ağda: internetli bir PC'de  pip download -r requirements.txt -d paketler
  ile indirip klasörü taşıyın, sonra  pip install --no-index --find-links paketler -r requirements.txt
"""

import argparse
import getpass
import html
import ipaddress
import itertools
import json
import logging
import os
import re
import socket
import sqlite3
import sys
import threading
import time
import traceback
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta
from time import perf_counter as sayac

try:
    import paramiko
    from netmiko import ConnectHandler
    from netmiko.ssh_autodetect import SSHDetect
    from netmiko.exceptions import (
        NetmikoAuthenticationException,
        NetmikoTimeoutException,
    )
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("Gerekli paketler eksik. Kurulum için:  pip install netmiko openpyxl")


def uygulama_klasoru():
    """exe olarak çalışırken exe'nin klasörü; normal çalışmada scriptin klasörü.
    (PyInstaller tek-dosya modunda __file__ geçici bir klasörü gösterir ve çıkışta silinir.)"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


UYGULAMA_KLASORU = uygulama_klasoru()


# ----------------------------------------------------------------------------
# AYARLAR
# ----------------------------------------------------------------------------
SSH_PORT = 22
PORT_TARAMA_TIMEOUT = 2          # saniye - port kontrolü zaman aşımı
PORT_TARAMA_THREAD = 300         # aynı anda kontrol edilecek IP sayısı (tüm gruplar tek havuzda)
SSH_THREAD = 20                  # TÜM gruplar toplamında aynı anda SSH ile bağlanılacak cihaz sayısı
GRUP_PARALEL = 4                 # aynı anda işlenen etiketli grup sayısı
MAX_HOST_VARSAYILAN = 65536      # tek bir network'te izin verilen en fazla adres (/16); fazlası atlanır
MAKS_BELLEK_MB = 4096           # bellek bu sınırı aşarsa program tanılama dosyası yazıp durur (0 = kapalı)
PARCA_BOYUTU = 10000             # port taraması IP'leri bu kadarlık parçalarla işler (bellek sabit kalır)
SADECE_SWITCH_KOMSULARI = True   # True: yalnızca ağ cihazı (switch/router vb.) olan komşular;
                                 #       sunucu, istemci, IP telefon, yazıcı, AP hariç
                                 # False: CDP/LLDP ile görülen tüm komşular
MAC_ESIK = 1                     # access portta bu sayıdan FAZLA MAC varsa raporla
TELEFON_PORT_ESIK = 2            # IP telefonlu portta (telefon + PC) bu sayıya kadar normal say
GECMIS_DB_VARSAYILAN = os.path.join(UYGULAMA_KLASORU, "envanter_gecmis.db")
ESKI_SSH_ALGORITMALARI = True    # True: eski cihazların sunduğu eski SSH algoritmalarına izin ver
                                 # (DH group14/group1-SHA1, CBC şifreler, ssh-rsa). Eski IOS/EXOS için gerekli.

PROGRAM_ADI = "Network Envanter"
PROGRAM_SURUMU = "1.0.0"
DERIN_TARAMA = True              # False (--derin-yok): stack durumu, port-channel ve VLAN için ek komutları çalıştırma
MAKS_CRED_DENEME = 0             # 0 = sınırsız; N > 0: bir cihazda en fazla N credential denenir (hesap kilitlenmesine karşı)

# Hangi credential'ın kaç cihazda çalıştığını tutar (sonraki cihazlarda
# önce çalışanı denemek için - gereksiz başarısız girişleri azaltır).
CRED_BASARI = {}

ANSI_RE = re.compile(r"\x1b\[[0-9;?]*[A-Za-z]")
PROMPT_SONU_RE = re.compile(r"[#>]\s*$")

# Çok iş parçacıklı çalışma için ortak araçlar
_CRED_KILIDI = threading.Lock()
_YAZ_KILIDI = threading.Lock()
SSH_SEMAFOR = threading.BoundedSemaphore(SSH_THREAD)   # main() --threads değerine göre yeniden kurar


_LOG = None                      # açık günlük dosyası (tarama başlayınca açılır)
_LOG_ONBELLEK = []               # günlük dosyası açılmadan önce yazılan satırlar (klasör henüz yok)


def _gunluk_yaz(mesaj):
    """Yalnızca günlük dosyasına yazar (saat damgalı; şifre benzeri değerler maskelenir). _YAZ_KILIDI altında çağrılır."""
    for satir in (str(mesaj).splitlines() or [""]):
        satir = f"{datetime.now():%H:%M:%S} {maskele(satir)}\n"
        if _LOG is not None:
            _LOG.write(satir)
        elif len(_LOG_ONBELLEK) < 5000:
            _LOG_ONBELLEK.append(satir)


def gunluk_ozel(mesaj):
    """Konsola yazılmayan, yalnızca günlüğe giden satır (ayrıntı, hata izi)."""
    with _YAZ_KILIDI:
        try:
            _gunluk_yaz(mesaj)
        except Exception:
            pass


def gunluk_ac(yol):
    """tarama.log dosyasını açar; o ana kadar yazılan satırları da içine alır."""
    global _LOG
    with _YAZ_KILIDI:
        os.makedirs(os.path.dirname(os.path.abspath(yol)), exist_ok=True)
        _LOG = open(yol, "w", encoding="utf-8", buffering=1)
        _LOG.write("".join(_LOG_ONBELLEK))
        _LOG_ONBELLEK.clear()


def gunluk_kapat():
    global _LOG
    with _YAZ_KILIDI:
        if _LOG is not None:
            try:
                _LOG.close()
            except Exception:
                pass
            _LOG = None


def yaz(mesaj=""):
    """Thread'ler aynı anda yazsa da satırlar birbirine karışmaz. Konsola ve (açıksa) günlük dosyasına yazar."""
    with _YAZ_KILIDI:
        print(mesaj, flush=True)
        try:
            _gunluk_yaz(mesaj)
        except Exception:
            pass                 # günlük yazılamazsa tarama durmasın


# ----------------------------------------------------------------------------
# TANILAMA: bellek bekçisi, durum satırı, tek cihaz deneme
# ----------------------------------------------------------------------------
IS_DURUMU = {}              # ip -> (iş parçacığı kimliği, başlangıç anı): şu an işlenen cihazlar
FAZ = "başlangıç"           # programın hangi aşamada olduğu (durum satırında ve tanılama dosyasında görünür)
HAM_KAYIT = None            # --cihaz modunda: [(komut, çıktı), ...]
BEKCI_ARALIK = 2            # saniye: bellek kontrol sıklığı
DURUM_ARALIK = 20           # saniye: [DURUM] satırı sıklığı
MASKE_RE = re.compile(r"(?i)\b(key|password|secret|community|auth-key|priv-key)(\s+\d\b)?(\s+)(\S+)")


def maskele(metin):
    """Ham çıktıda şifre/anahtar/community değerlerini '***' ile gizler."""
    return MASKE_RE.sub(lambda m: m.group(1) + (m.group(2) or "") + m.group(3) + "***", metin)


# --anonim: ham çıktıyı paylaşmadan önce IP, MAC, seri no ve cihaz adlarını tutarlı biçimde değiştirir.
# En iyi çaba: port açıklamaları, banner ve diğer serbest metinler DEĞİŞTİRİLMEZ; göndermeden önce gözden geçirin.
ANON_IP_RE = re.compile(r"(?<![\d.])((?:\d{1,3}\.){3}\d{1,3})(?!\d)")
ANON_MAC_RE = re.compile(r"(?<![0-9A-Fa-f.])(?:[0-9A-Fa-f]{4}\.){2}[0-9A-Fa-f]{4}(?![0-9A-Fa-f])"
                         r"|(?<![0-9A-Fa-f:\-])(?:[0-9A-Fa-f]{2}[:\-]){5}[0-9A-Fa-f]{2}(?![0-9A-Fa-f])")
ANON_SERI_RE = re.compile(r"(?i)((?:serial number|processor board id|system serial number|serial no\.?|\bSN)\s*[:=]?\s*)"
                          r"([A-Z0-9][A-Z0-9\-]{5,})")
ANON_ISIM_RE = [re.compile(p, re.M | re.I) for p in (
    r"^\s*Device ID:\s*(\S+)", r"System Name:\s*\"?([^\"\s]+)", r"^(\S+)\s+uptime is", r"^\s*Device name:\s*(\S+)",
    r"^\s*SysName:\s*(\S+)", r"^\s*Hostname:\s*(\S+)")]
ANON_SURUM_BAGLAM_RE = re.compile(r"(?:version|ver|img|image|release|bootrom|bios|firmware|fw|rev|build)\W{0,3}$", re.I)
ANON_GENEL_ADLAR = {"switch", "router", "cisco", "nexus", "arista", "extreme", "none", "unknown", "localhost", "device"}


class Anonimlestirici:
    """Aynı değer her yerde aynı takma adla değişir (ilişkiler korunur). Sürüm numaraları ve maskeler korunur."""

    def __init__(self, metinler):
        self.ip, self.mac, self.seri, self.isim = {}, {}, {}, {}
        adlar = set()
        for t in metinler:
            for desen in ANON_ISIM_RE:
                adlar.update(m.group(1).strip() for m in desen.finditer(t))
        for ad in sorted(adlar, key=len, reverse=True):
            if len(ad) < 3 or ad.lower() in ANON_GENEL_ADLAR or ANON_IP_RE.fullmatch(ad):
                continue
            takma = self.isim.get(ad.lower()) or f"HOST{len(set(self.isim.values())) + 1}"
            self.isim[ad.lower()] = takma
            kisa = ad.split(".")[0]
            if kisa != ad and len(kisa) >= 3 and kisa.lower() not in ANON_GENEL_ADLAR:
                self.isim.setdefault(kisa.lower(), takma)
        self.isim_re = [(re.compile(r"(?<![\w.\-])" + re.escape(k) + r"(?![\w\-])", re.I), v)
                        for k, v in sorted(self.isim.items(), key=lambda kv: len(kv[0]), reverse=True)]
        alanlar = {ad.split(".", 1)[1] for ad in adlar
                   if "." in ad and not ANON_IP_RE.fullmatch(ad) and re.search(r"[A-Za-z]", ad.split(".", 1)[1])}
        self.alan_re = [re.compile(r"(?<=\w)\." + re.escape(a) + r"(?![\w\-])", re.I)
                        for a in sorted(alanlar, key=len, reverse=True)]

    def _ip(self, m):
        ip = m.group(1)
        okt = ip.split(".")
        onceki = m.string[max(0, m.start() - 14):m.start()]
        if any(int(o) > 255 for o in okt) or okt[0] in ("0", "255") or ANON_SURUM_BAGLAM_RE.search(onceki):
            return ip                                      # IP değil (sürüm numarası), maske veya joker maske
        n = self.ip.setdefault(ip, len(self.ip))
        return f"10.99.{n // 250}.{n % 250 + 1}"

    def _mac(self, m):
        n = self.mac.setdefault(m.group(0).lower(), len(self.mac) + 1)
        ham = m.group(0)
        if "." in ham:
            return f"0000.0000.{n:04x}"
        ayrac = ":" if ":" in ham else "-"
        return ayrac.join(["00", "00", "00", "00", f"{n >> 8 & 255:02x}", f"{n & 255:02x}"])

    def _seri(self, m):
        orijinal = m.group(2)
        if orijinal not in self.seri:
            sekil = re.sub(r"[A-Za-z]", "X", re.sub(r"\d", "0", orijinal))
            no = str(len(self.seri) + 1)
            self.seri[orijinal] = sekil[:max(0, len(sekil) - len(no))] + no
        return m.group(1) + self.seri[orijinal]

    def __call__(self, metin):
        for desen, takma in self.isim_re:
            metin = desen.sub(takma, metin)
        for desen in self.alan_re:                         # kısa adı değişen cihazın alan adı ('.firma.local') kalmasın
            metin = desen.sub(".example.local", metin)
        metin = ANON_SERI_RE.sub(self._seri, metin)
        metin = ANON_MAC_RE.sub(self._mac, metin)
        return ANON_IP_RE.sub(self._ip, metin)


def zorla_cik(kod):
    os._exit(kod)


BELLEK_HATASI = ""          # bellek ölçülemezse nedeni (--kontrol'de gösterilir)


def _bellek_windows():
    """Windows: GetProcessMemoryInfo. 64-bit'te işaretçi/tutamaç türleri açıkça tanımlanmalıdır,
    aksi halde çağrı geçersiz tutamaçla gider ve 0 döner."""
    import ctypes
    from ctypes import wintypes

    class PMC(ctypes.Structure):
        _fields_ = [("cb", wintypes.DWORD), ("PageFaultCount", wintypes.DWORD),
                    ("PeakWorkingSetSize", ctypes.c_size_t), ("WorkingSetSize", ctypes.c_size_t),
                    ("QuotaPeakPagedPoolUsage", ctypes.c_size_t), ("QuotaPagedPoolUsage", ctypes.c_size_t),
                    ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t), ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
                    ("PagefileUsage", ctypes.c_size_t), ("PeakPagefileUsage", ctypes.c_size_t)]

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    psapi = ctypes.WinDLL("psapi", use_last_error=True)
    kernel32.GetCurrentProcess.restype = wintypes.HANDLE
    psapi.GetProcessMemoryInfo.argtypes = [wintypes.HANDLE, ctypes.POINTER(PMC), wintypes.DWORD]
    psapi.GetProcessMemoryInfo.restype = wintypes.BOOL
    bilgi = PMC()
    bilgi.cb = ctypes.sizeof(PMC)
    if not psapi.GetProcessMemoryInfo(kernel32.GetCurrentProcess(), ctypes.byref(bilgi), bilgi.cb):
        raise OSError("GetProcessMemoryInfo başarısız (hata kodu " + str(ctypes.get_last_error()) + ")")
    return bilgi.WorkingSetSize / 1048576


def bellek_mb():
    """Bu işlemin kullandığı bellek (MB). Ölçülemezse 0 döner ve nedeni BELLEK_HATASI'na yazılır."""
    global BELLEK_HATASI
    try:
        if os.name == "nt":
            return _bellek_windows()
        with open("/proc/self/statm") as f:
            return int(f.read().split()[1]) * os.sysconf("SC_PAGE_SIZE") / 1048576
    except Exception as e:
        BELLEK_HATASI = type(e).__name__ + ": " + str(e)
        return 0.0


def buyuk_degiskenler(esik=1_000_000):
    """Tüm iş parçacıklarının yığınlarında, bellekte çok yer tutan değişkenleri bulur."""
    isimler = {t.ident: t.name for t in threading.enumerate()}
    bulunan = []
    for tid, cerceve in sys._current_frames().items():
        f = cerceve
        while f is not None:
            try:
                for ad, deger in list(f.f_locals.items()):
                    if isinstance(deger, (str, bytes, bytearray, list, tuple, dict, set)) and len(deger) >= esik:
                        bulunan.append("[" + str(isimler.get(tid, tid)) + "] " + f.f_code.co_name + "() içinde '" + ad
                                       + "': " + type(deger).__name__ + ", " + f"{len(deger):,}" + " öğe/bayt")
            except Exception:
                pass
            f = f.f_back
    return bulunan


def tanilama_metni(mb, limit_mb):
    simdi = sayac()
    aktif = sorted(IS_DURUMU.items(), key=lambda kv: kv[1][1])
    satirlar = [
        "=== Network Envanter - bellek tanılama ===",
        "Zaman         : " + f"{datetime.now():%Y-%m-%d %H:%M:%S}",
        "Bellek        : " + f"{mb:.0f} MB (sınır {limit_mb} MB)",
        "Aşama         : " + FAZ,
        "İş parçacığı  : " + str(threading.active_count()),
        "İşlenen cihaz : " + str(len(aktif)),
        "Komut satırı  : " + " ".join(sys.argv),
        "Python        : " + sys.version.split()[0] + "   paramiko " + getattr(paramiko, "__version__", "?"),
        "", "--- Büyük değişkenler (1 MB üzeri) ---",
    ]
    satirlar.extend(buyuk_degiskenler() or ["(bulunamadı)"])
    cerceveler = sys._current_frames()
    for ip, (tid, bas) in aktif:
        satirlar.append("")
        satirlar.append("--- Cihaz " + ip + ": " + f"{simdi - bas:.0f}" + " sn'dir işleniyor ---")
        if cerceveler.get(tid) is not None:
            satirlar.extend(l.rstrip() for l in traceback.format_stack(cerceveler[tid])[-8:])
    ana = cerceveler.get(threading.main_thread().ident)
    if ana is not None:
        satirlar.append("")
        satirlar.append("--- Ana iş parçacığı ---")
        satirlar.extend(l.rstrip() for l in traceback.format_stack(ana)[-8:])
    return "\n".join(satirlar)


def bellek_bekcisi(limit_mb, klasor):
    """
    Arka planda bellek kullanımını izler: DURUM_ARALIK saniyede bir durum satırı yazar; limit aşılırsa
    tanılama dosyası yazıp programı durdurur (bilgisayarın belleğini doldurmasını önler).
    Dönüş: durdurmak için set() edilecek Event.
    """
    durdur = threading.Event()

    def calis():
        son_durum = sayac()
        while not durdur.wait(BEKCI_ARALIK):
            mb = bellek_mb()
            if limit_mb and mb > limit_mb:
                yol = os.path.join(klasor, f"bellek_tanilama_{datetime.now():%Y%m%d_%H%M%S}.txt")
                try:
                    os.makedirs(klasor, exist_ok=True)
                    with open(yol, "w", encoding="utf-8") as f:
                        f.write(tanilama_metni(mb, limit_mb))
                except Exception as e:
                    yol = "(dosya yazılamadı: " + str(e) + ")"
                yaz("\n[HATA] Bellek sınırı aşıldı (" + f"{mb:.0f} MB > {limit_mb} MB" + "), program durduruldu.\n"
                    "       Tanılama dosyası: " + yol + "\n"
                    "       Bu dosyayı paylaşırsanız sorunun nedenini bulabiliriz.")
                zorla_cik(2)
                return
            simdi = sayac()
            if simdi - son_durum >= DURUM_ARALIK:
                son_durum = simdi
                aktif = list(IS_DURUMU.items())
                ek = ""
                if aktif:
                    ip, (_, bas) = min(aktif, key=lambda kv: kv[1][1])
                    ek = " | en uzun süren: " + ip + " (" + f"{simdi - bas:.0f}" + " sn)"
                yaz("[DURUM] " + FAZ + " | bellek " + (f"{mb:.0f} MB" if mb > 0 else "ölçülemiyor") + " | iş parçacığı "
                    + str(threading.active_count()) + " | işlenen cihaz " + str(len(aktif)) + ek)

    threading.Thread(target=calis, daemon=True, name="bekci").start()
    return durdur


class KayitliBaglanti:
    """--cihaz modunda: bağlantının komut çıktılarını kaydeden ince sarmalayıcı."""
    def __init__(self, baglanti):
        self._b = baglanti

    def send_command(self, komut, *a, **kw):
        try:
            cikti = self._b.send_command(komut, *a, **kw)
        except Exception as e:
            HAM_KAYIT.append((komut, "(HATA: " + type(e).__name__ + ": " + str(e) + ")"))
            raise
        HAM_KAYIT.append((komut, cikti))
        return cikti

    def __getattr__(self, ad):
        return getattr(self._b, ad)


# ----------------------------------------------------------------------------
# DOSYA OKUMA
# ----------------------------------------------------------------------------
def satirlari_oku(dosya, strip=True):
    """Boş satırları ve '#' ile başlayan yorum satırlarını atlayarak okur."""
    with open(dosya, encoding="utf-8-sig") as f:
        for ham in f:
            satir = ham.rstrip("\r\n")
            if not satir.strip() or satir.lstrip().startswith("#"):
                continue
            yield satir.strip() if strip else satir


def host_sayisi(net):
    """Network'teki taranabilir adres sayısı (ağ ve yayın adresi hariç)."""
    return net.num_addresses if net.prefixlen >= net.max_prefixlen - 1 else net.num_addresses - 2


def sayi_yaz(n):
    return f"{n:,}".replace(",", ".")


class AgKumesi:
    """Network'lere ait adresleri bellekte TUTMADAN 'ip in kume' sorgusu yapar."""
    def __init__(self, networkler):
        self.networkler = list(networkler)

    def __contains__(self, ip):
        try:
            adres = ipaddress.ip_address(str(ip))
        except ValueError:
            return False
        return any(adres.version == n.version and adres in n for n in self.networkler)


def dosya_adi_temizle(ad):
    """Dosya adında kullanılamayan karakterleri '_' yapar (Türkçe karakter ve boşluk korunur)."""
    ad = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", ad)
    return re.sub(r"\s+", " ", ad).strip().strip(".")


def network_satirlarini_coz(satirlar, max_host=MAX_HOST_VARSAYILAN):
    """
    Her satırda bir network ve (isteğe bağlı) etiketi:  10.1.1.0/24-Kat1_Insan Kaynaklari
    Etiket yoksa network'ün kendi adı kullanılır. Aynı etiketi taşıyan satırlar tek grupta toplanır.
    Dönüş: {etiket: [network, ...]}  (sıra korunur)
    """
    gruplar = {}
    for satir in satirlar:
        satir = satir.split("#")[0].strip()          # satır sonu yorumu
        if not satir:
            continue
        adres, _, etiket = satir.partition("-")      # ilk '-' network ile etiketi ayırır
        try:
            net = ipaddress.ip_network(adres.strip(), strict=False)
        except ValueError:
            yaz(f"[UYARI] Geçersiz network satırı atlandı: {satir}")
            continue
        if net.version != 4:
            yaz(f"[UYARI] {net} atlandı: IPv6 desteklenmiyor.")
            continue
        if host_sayisi(net) > max_host:
            yaz(f"[UYARI] {net} atlandı: {sayi_yaz(host_sayisi(net))} adres var, sınır {sayi_yaz(max_host)}. "
                  f"Daha küçük parçalara bölün (örn. /16 veya /24) ya da --max-host ile sınırı artırın.")
            continue
        etiket = dosya_adi_temizle(etiket) or str(net).replace("/", "_")
        gruplar.setdefault(etiket, []).append(net)
    return gruplar


def networkleri_yukle(dosya, max_host=MAX_HOST_VARSAYILAN):
    """networks.txt dosyasını okur (satır biçimi için network_satirlarini_coz'e bakın)."""
    return network_satirlarini_coz(satirlari_oku(dosya), max_host)


def credentiallari_yukle(dosya):
    """Her satırda bir credential: kullanici:sifre (şifrede ':' olabilir)."""
    liste = []
    for satir in satirlari_oku(dosya, strip=False):
        if ":" not in satir:
            yaz("[UYARI] 'kullanici:sifre' formatında olmayan satır atlandı.")
            continue
        kullanici, sifre = satir.split(":", 1)
        liste.append((kullanici.strip(), sifre))
    return liste


def credentiallari_hazirla(args):
    """Credential kaynağı (öncelik sırasıyla): --sifre-sor  >  ENVANTER_KULLANICI / ENVANTER_SIFRE ortam
    değişkenleri  >  credentials.txt. Dönüş: (credential listesi, kaynağın açıklaması)."""
    if args.sifre_sor:
        kullanici = input("Kullanıcı adı: ").strip()
        sifre = getpass.getpass("Şifre (ekranda görünmez): ")
        return ([(kullanici, sifre)] if kullanici and sifre else []), "komut satırı (--sifre-sor)"
    kullanici, sifre = os.environ.get("ENVANTER_KULLANICI"), os.environ.get("ENVANTER_SIFRE")
    if kullanici and sifre is not None:
        return [(kullanici, sifre)], "ortam değişkenleri (ENVANTER_KULLANICI / ENVANTER_SIFRE)"
    liste = credentiallari_yukle(args.credentials)
    try:
        if os.name != "nt" and os.stat(args.credentials).st_mode & 0o077:
            yaz(f"[UYARI] {args.credentials} başka kullanıcılar tarafından okunabilir. "
                f"Düzeltmek için:  chmod 600 {args.credentials}")
    except OSError:
        pass
    return liste, os.path.abspath(args.credentials)


ORNEK_NETWORKS = """# Network listesi. Her satır:  <network>-<etiket>   (etiket yoksa network adı kullanılır)
# Aynı etiketli satırlar tek grupta toplanır; her grup kendi Excel ve HTML dosyasını üretir.
# '#' ile başlayan satırlar yorumdur.
10.1.1.0/24-Kat1_Insan_Kaynaklari
10.1.2.0/24-Kat1_Insan_Kaynaklari
192.168.50.0/24-Depo
"""
ORNEK_CREDENTIALS = """# Her satır:  kullanici:sifre   (şifrede ':' olabilir)
# ÖNERİ: yalnızca okuma yetkili bir hesap kullanın. Bu dosyayı kimseyle paylaşmayın, depoya eklemeyin.
okuma_hesabi:BURAYA_SIFRE
"""


def ornek_dosyalari_olustur(klasor="."):
    """--ornek-olustur: networks.example.txt ve credentials.example.txt yazar (var olanın üstüne yazmaz)."""
    for ad, icerik in (("networks.example.txt", ORNEK_NETWORKS), ("credentials.example.txt", ORNEK_CREDENTIALS)):
        yol = os.path.join(klasor, ad)
        if os.path.exists(yol):
            yaz(f"[*] {yol} zaten var, dokunulmadı.")
            continue
        with open(yol, "w", encoding="utf-8") as f:
            f.write(icerik)
        yaz(f"[OK] {yol} oluşturuldu. Düzenleyip networks.txt / credentials.txt adıyla kaydedin.")


# ----------------------------------------------------------------------------
# AĞ TARAMA
# ----------------------------------------------------------------------------
def port_acik_mi(ip):
    try:
        with socket.create_connection((str(ip), SSH_PORT), timeout=PORT_TARAMA_TIMEOUT):
            return True
    except OSError:
        return False


def acik_portlari_tara(ipler, toplam=None):
    """
    IP'leri (tüm gruplar birlikte) tek havuzda tarar; SSH portu açık olanların kümesini verir.
    ipler bir liste ya da üreteç olabilir. Adresler PARCA_BOYUTU'luk parçalarla işlenir:
    milyonlarca adres olsa bile bellek kullanımı sabit kalır. toplam verilirse ilerleme yazılır.
    """
    acik, taranan = set(), 0
    kaynak = iter(ipler)
    son_yazi = sayac()
    with ThreadPoolExecutor(max_workers=max(1, PORT_TARAMA_THREAD)) as ex:
        while True:
            parca = list(itertools.islice(kaynak, PARCA_BOYUTU))
            if not parca:
                break
            for ip, acik_mi in zip(parca, ex.map(port_acik_mi, parca)):
                if acik_mi:
                    acik.add(str(ip))
            taranan += len(parca)
            if toplam and sayac() - son_yazi >= 10:
                son_yazi = sayac()
                yaz(f"[*] Port taraması: {sayi_yaz(taranan)} / {sayi_yaz(toplam)} "
                    f"(%{100 * taranan // toplam}) - {len(acik)} cihazda SSH açık")
    return acik


# ----------------------------------------------------------------------------
# CİHAZ TÜRÜ TESPİTİ VE SSH BAĞLANTISI
# ----------------------------------------------------------------------------
def paramiko_ana_surum():
    ilk = paramiko.__version__.split(".")[0]
    return int(ilk) if ilk.isdigit() else 0


def ssh_ortamini_hazirla():
    """
    - paramiko'nun ekrana bastığı traceback/uyarı çıktılarını susturur.
    - Yeni paramiko sürümlerinde varsayılan olarak kapalı olan eski SSH algoritmalarını
      (eski Cisco IOS, Extreme vb. cihazlar yalnızca bunları sunar) tercih listesine ekler.
    """
    logging.getLogger("paramiko").setLevel(logging.CRITICAL)
    if paramiko_ana_surum() >= 5:
        yaz("[UYARI] Paramiko " + paramiko.__version__ + " kurulu. 5.x sürümü SHA-1 tabanlı tüm SSH anahtar\n"
            "        değişimlerini (diffie-hellman-group1/group14/group-exchange-sha1) ve SHA-1 'ssh-rsa'\n"
            "        imzasını kaldırdı: eski IOS/IOS-XE cihazlar (3560, 3750, 3850, eski yazılımlı 9xxx vb.)\n"
            "        bağlanamaz. Çözüm:  pip install \"paramiko<5\"\n")
    if not ESKI_SSH_ALGORITMALARI:
        return
    T = paramiko.Transport
    eklenecekler = [
        ("_preferred_kex", "_kex_info", ["diffie-hellman-group-exchange-sha1",
                                         "diffie-hellman-group14-sha1",
                                         "diffie-hellman-group1-sha1"]),
        ("_preferred_keys", "_key_info", ["ssh-rsa", "ssh-dss"]),
        ("_preferred_ciphers", "_cipher_info", ["aes128-cbc", "aes192-cbc", "aes256-cbc", "3des-cbc"]),
        ("_preferred_macs", "_mac_info", ["hmac-sha1", "hmac-sha1-96", "hmac-md5", "hmac-md5-96"]),
    ]
    for tercih_adi, bilgi_adi, adaylar in eklenecekler:
        mevcut = tuple(getattr(T, tercih_adi, ()))
        desteklenen = getattr(T, bilgi_adi, {})
        ek = tuple(a for a in adaylar if a in desteklenen and a not in mevcut)
        if ek:
            setattr(T, tercih_adi, mevcut + ek)       # sona eklenir: modern algoritmalar yine öncelikli


def ssh_hata_nedeni(ip):
    """
    Bağlantı kurulamadığında asıl nedenin SSH algoritma uyumsuzluğu olup olmadığını anlar.
    (Netmiko bunu "zaman aşımı" gibi gösterebiliyor.) Uyumsuzluk yoksa None döner.
    """
    t = None
    try:
        t = paramiko.Transport((str(ip), SSH_PORT))
        t.banner_timeout = 15
        t.start_client(timeout=15)
        return None
    except paramiko.SSHException as e:
        mesaj = str(e).lower()
        if "no acceptable" in mesaj or "incompatible" in mesaj:
            sonuc = ("SSH algoritma uyumsuzluğu (paramiko " + paramiko.__version__ + "): " + str(e))
            if not ESKI_SSH_ALGORITMALARI:
                sonuc += " - ESKI_SSH_ALGORITMALARI = True yapın"
            elif paramiko_ana_surum() >= 5:
                sonuc += (" - Paramiko 5.x tüm SHA-1 anahtar değişimlerini kaldırdı; eski IOS/IOS-XE için "
                          "paramiko 4.x kurun: pip install \"paramiko<5\"")
            return sonuc
        return None
    except Exception:
        return None
    finally:
        if t is not None:
            try:
                t.close()
            except Exception:
                pass


def ham_komut(baglanti, komut, sessizlik=1.5, en_fazla=12, en_cok_bayt=2_000_000):
    """
    Cihaz türü henüz bilinmeden komut çalıştırır (sayfalama / prompt ayarı
    yapılmamış, genel bir bağlantı üzerinden). Çıktı gelmesi bitene kadar bekler.
    """
    baglanti.clear_buffer()
    baglanti.write_channel(komut + "\n")
    cikti, basla, son = "", time.time(), time.time()
    while time.time() - basla < en_fazla:
        time.sleep(0.3)
        parca = baglanti.read_channel()
        if parca:
            cikti += parca
            son = time.time()
            if len(cikti) > en_cok_bayt:                # kontrolsüz akan çıktıya karşı güvenlik sınırı
                break
        elif cikti and (time.time() - son > sessizlik
                        or (time.time() - son > 0.5 and PROMPT_SONU_RE.search(cikti))):
            break                                  # çıktı bitti (sessizlik veya prompt göründü)
    return ANSI_RE.sub("", cikti)


def surucu_belirle(version_cikti):
    """'show version' çıktısından Netmiko sürücü adını belirler."""
    if re.search(r"Cisco Nexus|NX-OS", version_cikti, re.I):
        return "cisco_nxos"
    if re.search(r"Cisco IOS|IOS[- ]XE|Cisco Internetwork Operating System", version_cikti, re.I):
        return "cisco_ios"
    if re.search(r"\bArista\b|vEOS", version_cikti):
        return "arista_eos"
    if re.search(r"ExtremeXOS|Switch Engine|^\s*(?:Switch|Slot-\d+)\s*:\s*\d{6}-\d{2}-\d{2}",
                 version_cikti, re.I | re.M):
        return "extreme_exos"
    if re.search(r"\bJunos\b|\bJUNOS\b", version_cikti):
        return "juniper_junos"
    # Huawei VRP 'show version'ı tanımaz; kendine özgü hata imzası da onu ele verir (Comware '%' ile başlar)
    if re.search(r"Huawei Versatile Routing Platform|VRP \(R\) software|^\s*Error: Unrecognized command found at '\^' position",
                 version_cikti, re.I | re.M):
        return "huawei"
    return None


def cihaz_turunu_tespit_et(parametreler):
    """Cihaza bağlanıp 'show version' ile türünü tespit eder. Dönüş: (surucu, ham_cikti)"""
    tespit = SSHDetect(device_type="autodetect", **parametreler)
    try:
        cikti = ham_komut(tespit.connection, "show version")
    finally:
        try:
            tespit.connection.disconnect()
        except Exception:
            pass
    if HAM_KAYIT is not None:
        HAM_KAYIT.append(("[tür tespiti] show version", cikti))
    return surucu_belirle(cikti), cikti


def ssh_baglan(ip, credentials, zorla_surucu=None):
    """
    Credential'ları sırayla dener, ilk başarılı olanla bağlanır.
    Dönüş: (baglanti, surucu_adi, hata_mesaji)
    """
    sirali = sorted(credentials, key=lambda c: -CRED_BASARI.get(c, 0))
    if MAKS_CRED_DENEME > 0:
        sirali = sirali[:MAKS_CRED_DENEME]       # hesap kilitlenmesine karşı: cihaz başına deneme üst sınırı
    for kullanici, sifre in sirali:
        parametreler = {
            "host": str(ip),
            "username": kullanici,
            "password": sifre,
            "secret": sifre,               # kullanıcı '>' modunda gelirse enable için
            "conn_timeout": 10,
            "auth_timeout": 20,
            "banner_timeout": 20,
        }
        try:
            if zorla_surucu:                 # --cihaz-tipi: Netmiko sürücüsü elle verildi, tür tespiti yapılmaz
                baglanti = ConnectHandler(device_type=zorla_surucu, **parametreler)
                with _CRED_KILIDI:
                    CRED_BASARI[(kullanici, sifre)] = CRED_BASARI.get((kullanici, sifre), 0) + 1
                return baglanti, zorla_surucu, None
            surucu, cikti = cihaz_turunu_tespit_et(parametreler)
            with _CRED_KILIDI:
                CRED_BASARI[(kullanici, sifre)] = CRED_BASARI.get((kullanici, sifre), 0) + 1

            if surucu is None:
                satirlar = [s.strip() for s in cikti.splitlines()
                            if s.strip() and "show version" not in s]
                ipucu = satirlar[0][:70] if satirlar else "cihaz yanıt vermedi"
                return None, None, f"Desteklenmeyen cihaz türü (ilk satır: {ipucu})"

            baglanti = ConnectHandler(device_type=surucu, **parametreler)
            return baglanti, surucu, None
        except NetmikoAuthenticationException:
            continue                       # sıradaki credential'ı dene
        except NetmikoTimeoutException:
            return None, None, ssh_hata_nedeni(ip) or "SSH bağlantısı zaman aşımına uğradı"
        except Exception as e:
            ilk = str(e).splitlines()[0] if str(e) else ""
            return None, None, ssh_hata_nedeni(ip) or f"SSH hatası: {type(e).__name__}: {ilk}"
    return None, None, ("Kimlik doğrulama başarısız (" +
                        (f"ilk {MAKS_CRED_DENEME} credential denendi; --max-cred-deneme ile artırılabilir"
                         if 0 < MAKS_CRED_DENEME < len(credentials) else "tüm credential'lar denendi") + ")")


# ----------------------------------------------------------------------------
# ORTAK YARDIMCILAR
# ----------------------------------------------------------------------------
def ara(desen, metin, flags=re.M):
    """Regex'in ilk grubunu döndürür, bulamazsa boş string."""
    m = re.search(desen, metin, flags)
    return m.group(1).strip() if m else ""


LLDP_KOD = {"B": "Bridge", "R": "Router", "T": "Telephone", "W": "WLAN",
            "C": "DOCSIS", "S": "Station", "O": "Other", "P": "Repeater"}


def lldp_capability_duzelt(metin):
    """Cisco'nun 'B,R' gibi kısa kodlarını 'Bridge, Router' yapar."""
    parcalar = [p.strip().strip('"') for p in metin.split(",") if p.strip()]
    return ", ".join(LLDP_KOD.get(p, p) if len(p) == 1 else p for p in parcalar)


# Komşu sınıflandırma: hangi komşular "ağ cihazı" sayılır (envantere, keşfe ve haritaya girer)?
# Yanlış sınıflanan bir cihaz olursa Excel'deki "Hariç Tutulan Komşular" sayfasından görüp
# aşağıdaki kalıplara kendi ortamınızdaki ürün/marka adlarını ekleyebilirsiniz.
ISTEMCI_DESENI = re.compile(
    r"VMware|ESXi?\b|vSphere|Hyper-V|\bKVM\b|QEMU|Proxmox|Nutanix|\bXen\b|Linux|Ubuntu|Debian|"
    r"CentOS|Red Hat|Windows|IP Phone|\bPhone\b|Polycom|Yealink|Grandstream|LaserJet|OfficeJet|"
    r"JetDirect|Printer|Xerox|Lexmark|Ricoh|Kyocera|NetApp|Synology|QNAP|iDRAC|\biLO\b|Camera|"
    r"Hikvision|\bAXIS\b", re.I)
AG_ISTISNA_DESENI = re.compile(r"Cumulus|SONiC|OpenWrt|MikroTik|RouterOS|VyOS|pfSense|OPNsense", re.I)
AG_DESENI = re.compile(
    r"\bSwitch\b|\bRouter\b|Catalyst|Nexus|NX-OS|\bIOS\b|Arista|\bEOS\b|Extreme|EXOS|Juniper|JUNOS|"
    r"Aruba|ProCurve|Comware|Huawei|\bVRP\b|Forti(?:Gate|Switch)|PAN-OS|Palo Alto|Brocade|Ruckus|"
    r"PowerSwitch|Force10|Ubiquiti|EdgeSwitch|Cisco|" + AG_ISTISNA_DESENI.pattern, re.I)


def komsu_degerlendir(k):
    """Komşu bir ağ cihazı (switch/router vb.) mı? Dönüş: (ag_cihazi_mi, neden)"""
    caps = k["capabilities"].lower()
    platform = k["platform"]
    if any(x in caps for x in ("station", "host", "telephone", "phone")):
        return False, "İstemci/host (capabilities: " + k["capabilities"] + ")"
    # Bazı sunucular (ör. ESXi) kendini CDP'de "Switch" diye tanıtır: yazılım imzasına da bakılır
    if ISTEMCI_DESENI.search(platform) and not AG_ISTISNA_DESENI.search(platform):
        return False, "Sunucu/telefon/yazıcı vb. (platform: " + platform[:40] + ")"
    if caps:
        if k["protokol"] == "CDP":
            ag = "switch" in caps or "router" in caps
        else:
            ag = ("bridge" in caps or "router" in caps) and not any(
                x in caps for x in ("wlan", "access point"))
        if ag:
            return True, ""
        return False, "Ağ cihazı değil (capabilities: " + k["capabilities"] + ")"
    # Capability bilgisi hiç gelmediyse platform / hostname ipucuna bak
    if AG_DESENI.search(platform + " " + k["komsu"]):
        return True, ""
    return False, "Tür belirlenemedi (capability bilgisi yok)"


def switch_mi(k):
    return komsu_degerlendir(k)[0]


def kisa_ad(ad):
    """'SW1.firma.local' -> 'sw1' (IP / MAC ise olduğu gibi bırakır)."""
    ad = ad.strip()
    if re.fullmatch(r"[\d.]+", ad) or ":" in ad or re.fullmatch(r"(?:[0-9a-f]{4}\.){2}[0-9a-f]{4}", ad, re.I):
        return ad.lower()
    return ad.split(".")[0].lower()


def port_anahtar(port):
    """'GigabitEthernet1/0/1' ve 'Gi1/0/1' aynı anahtara döner ('gi1/0/1')."""
    m = re.match(r"([A-Za-z]+)\s*([\d/:.\-].*)", port.strip())
    return (m.group(1)[:2].lower() + m.group(2)) if m else port.strip().lower()


# Arayüz adı kısaltmaları: YALNIZCA gösterim için (Excel ve topoloji haritası).
# Eşleştirmede ve geçmiş veritabanında kullanılan asıl adlar değişmez.
PORT_KISALT = {
    "fastethernet": "Fa", "fas": "Fa", "fa": "Fa",
    "gigabitethernet": "Gi", "gig": "Gi", "gi": "Gi",
    "tengigabitethernet": "Te", "tengige": "Te", "ten": "Te", "te": "Te",
    "twentyfivegige": "Twe", "twentyfivegigabitethernet": "Twe", "twe": "Twe",
    "fortygigabitethernet": "Fo", "fortygige": "Fo", "fo": "Fo",
    "hundredgige": "Hu", "hundredgigabitethernet": "Hu", "hu": "Hu",
    "twogigabitethernet": "Tw", "tw": "Tw",
    "fivegigabitethernet": "Fi", "fi": "Fi",
    "ethernet": "Et", "eth": "Et", "et": "Et",
    "port-channel": "Po", "portchannel": "Po", "po": "Po",
    "vlan": "Vl", "vl": "Vl",
    "loopback": "Lo", "lo": "Lo",
    "management": "Ma",
    "tunnel": "Tu", "tu": "Tu",
    "serial": "Se",
    "bundle-ether": "BE",
}
PORT_ADI_RE = re.compile(r"([A-Za-z][A-Za-z\-]*)[ \t]*(\d[\w/:.\-]*)")
PORT_MAC_RE = re.compile(r"(?:[0-9a-f]{4}\.){2}[0-9a-f]{4}|(?:[0-9a-f]{2}[:\-]){5}[0-9a-f]{2}", re.I)


def port_kisalt(ad):
    """'TenGigabitEthernet1/0/1' -> 'Te1/0/1', 'FastEthernet0/1' -> 'Fa0/1', 'Ethernet1/1' -> 'Et1/1',
    'Port-channel5' -> 'Po5'. Tanınmayan adlar (MAC adresi, açıklama, EXOS '1:5' vb.) aynen döner."""
    if not ad:
        return ad
    temiz = ad.strip()
    if PORT_MAC_RE.fullmatch(temiz):
        return ad
    m = PORT_ADI_RE.fullmatch(temiz)
    kisa = PORT_KISALT.get(m.group(1).lower()) if m else None
    return kisa + m.group(2) if kisa else ad


def komsulari_birlestir(*listeler):
    """CDP ve LLDP'den gelen aynı komşuyu tek satırda birleştirir."""
    sonuc = {}
    for liste in listeler:
        for k in liste:
            anahtar = (port_anahtar(k["yerel_port"]), kisa_ad(k["komsu"]))
            if anahtar in sonuc:
                mevcut = sonuc[anahtar]
                if k["protokol"] not in mevcut["protokol"]:
                    mevcut["protokol"] += "+" + k["protokol"]
                for alan in ("komsu_ip", "platform", "capabilities", "uzak_port"):
                    if not mevcut[alan] and k[alan]:
                        mevcut[alan] = k[alan]
            else:
                sonuc[anahtar] = dict(k)
    return list(sonuc.values())


# ----------------------------------------------------------------------------
# CISCO: model/seri + CDP + LLDP AYRIŞTIRMA
# ----------------------------------------------------------------------------
ENVANTER_RE = re.compile(
    r'NAME:\s*"(?P<name>[^"]*)"\s*,\s*DESCR:\s*"(?P<descr>[^"]*)"\s*'
    r'PID:[ \t]*(?P<pid>[^,\r\n]*?)[ \t]*,[ \t]*VID:[ \t]*(?P<vid>[^,\r\n]*?)[ \t]*,'
    r'[ \t]*SN:[ \t]*(?P<sn>[^\s,]*)',
    re.IGNORECASE,
)


def model_ve_seri_bul(inventory_out, version_out):
    """
    'show inventory' çıktısından model (PID) ve seri numarasını çıkarır.
    Stack varsa her üye için ayrı ayrı alır. Bulamazsa 'show version'a bakar.
    """
    kayitlar = [m.groupdict() for m in ENVANTER_RE.finditer(inventory_out)]

    # 1) Stack üyeleri ("Switch 1", "1" ...)  2) Chassis  3) İlk kayıt
    secilen = [k for k in kayitlar if re.fullmatch(r"(Switch\s*)?\d+", k["name"].strip(), re.I)]
    if not secilen:
        secilen = [k for k in kayitlar if k["name"].strip().lower() == "chassis"]
    if not secilen:
        secilen = kayitlar[:1]

    modeller = [k["pid"] for k in secilen if k["pid"]]
    seriler = [k["sn"] for k in secilen if k["sn"]]

    # show inventory'den bulunamadıysa show version'dan dene
    if not modeller:
        m = (re.search(r"Model [Nn]umber\s*:\s*(\S+)", version_out)
             or re.search(r"cisco\s+(\S+)\s+\(.*?\)\s+processor", version_out, re.I)
             or re.search(r"cisco\s+(Nexus\S*\s+\S+)\s+Chassis", version_out, re.I))
        if m:
            modeller = [m.group(1)]
    if not seriler:
        m = (re.search(r"System [Ss]erial [Nn]umber\s*:\s*(\S+)", version_out)
             or re.search(r"Processor board ID\s+(\S+)", version_out))
        if m:
            seriler = [m.group(1)]

    return "; ".join(modeller), "; ".join(seriler)


def cdp_komsulari_ayristir(cdp_out):
    """'show cdp neighbors detail' çıktısını (IOS ve NX-OS) ayrıştırır."""
    komsular = []
    for blok in re.split(r"-{10,}", cdp_out):
        m = re.search(r"Device ID:\s*(\S+)", blok)
        if not m:
            continue
        # NX-OS: "SW2(FDO1234ABCD)" -> "SW2"
        komsu_adi = re.sub(r"\(.*\)$", "", m.group(1)).strip()

        ip_m = re.search(r"IP(?:v4)?\s+address:\s*(\d{1,3}(?:\.\d{1,3}){3})", blok, re.I)
        plat_m = re.search(r"Platform:\s*(.*?),\s*Capabilities:\s*([^\r\n]*)", blok)
        port_m = re.search(r"Interface:\s*([^,\r\n]+),\s*Port ID \(outgoing port\):\s*([^\r\n]+)", blok)

        komsular.append({
            "komsu": komsu_adi,
            "komsu_ip": ip_m.group(1) if ip_m else "",
            "platform": plat_m.group(1).strip() if plat_m else "",
            "capabilities": plat_m.group(2).strip() if plat_m else "",
            "yerel_port": port_m.group(1).strip() if port_m else "",
            "uzak_port": port_m.group(2).strip() if port_m else "",
            "protokol": "CDP",
        })
    return komsular


def lldp_cisco_ayristir(out):
    """Cisco IOS/IOS-XE ve NX-OS 'show lldp neighbors detail' çıktısını ayrıştırır."""
    if "Local Intf:" in out:                                   # IOS / IOS-XE
        bloklar = re.split(r"(?m)^[ \t]*Local Intf:", out)[1:]
        ios = True
    else:                                                      # NX-OS
        bloklar = [b for b in re.split(r"(?m)^(?=Chassis id:)", out) if "Chassis id:" in b]
        ios = False

    komsular = []
    for blok in bloklar:
        if ios:
            ilk = blok.strip().splitlines()
            yerel = ilk[0].strip() if ilk else ""
        else:
            yerel = ara(r"^[ \t]*Local Port id:[ \t]*(\S+)", blok)

        chassis = ara(r"^[ \t]*Chassis id:[ \t]*(\S+)", blok)
        ad = ara(r"^[ \t]*System Name:[ \t]*(\S[^\r\n]*)", blok) or chassis
        uzak = ara(r"^[ \t]*Port id:[ \t]*(\S[^\r\n]*)", blok)
        caps = (ara(r"^[ \t]*System Capabilities:[ \t]*([^\r\n]*)", blok)
                or ara(r"^[ \t]*Enabled Capabilities:[ \t]*([^\r\n]*)", blok))
        ip = ara(r"(?:Management Address:|\bIP:)[ \t]*(\d{1,3}(?:\.\d{1,3}){3})", blok)
        aciklama = ara(r"^[ \t]*System Description:[ \t]*\r?\n?[ \t]*([^\r\n]*)", blok)

        if not (ad or uzak):
            continue
        komsular.append({
            "komsu": ad,
            "komsu_ip": ip,
            "platform": aciklama[:100],
            "capabilities": lldp_capability_duzelt(caps),
            "yerel_port": yerel,
            "uzak_port": uzak,
            "protokol": "LLDP",
        })
    return komsular


# ----------------------------------------------------------------------------
# ARISTA / EXTREME: LLDP AYRIŞTIRMA (iki platformun formatı benzerdir)
#   Arista : "Interface Ethernet1 detected 1 LLDP neighbors:"  + "Neighbor ..."
#   EXOS   : "LLDP Port 1:2 detected 1 neighbor"               + "Neighbor: ..."
# ----------------------------------------------------------------------------
LLDP_BASLIK_RE = re.compile(
    r"(?m)^[ \t]*(?:Interface[ \t]+(\S+)[ \t]+detected|LLDP Port[ \t]+(\S+)[ \t]+detected)[^\n]*\n"
)


def lldp_arista_exos_ayristir(out):
    komsular = []
    parcalar = LLDP_BASLIK_RE.split(out)          # [on, g1, g2, govde, g1, g2, govde, ...]
    for i in range(1, len(parcalar), 3):
        yerel = parcalar[i] or parcalar[i + 1] or ""
        govde = parcalar[i + 2]
        bloklar = re.split(r"(?m)^[ \t]*Neighbor\b[^\n]*\n", govde)[1:] or [govde]

        for blok in bloklar:
            chassis = ara(r'Chassis ID[ \t]*:[ \t]*"?([^"\r\n]+)', blok)
            uzak = ara(r'^[ \t]*Port ID[ \t]*:[ \t]*"?([^"\r\n]+)', blok)
            ad = ara(r'System Name:[ \t]*"?([^"\r\n]*)', blok) or chassis
            caps = (ara(r'System Capabilities[ \t]*:[ \t]*"?([^"\r\n]*)', blok)
                    or ara(r'Enabled Capabilities[ \t]*:[ \t]*"?([^"\r\n]*)', blok))
            ip = ara(r"Management Address[ \t]*:[ \t]*(\d{1,3}(?:\.\d{1,3}){3})", blok)

            aciklama = ""
            m = re.search(r'System Description:[ \t]*"(.*?)"', blok, re.S)
            if m:
                # EXOS uzun satırı "\" + satır sonu ile böler; Arista düz satır sonu kullanır
                aciklama = re.sub(r"\\\s*\n\s*", "", m.group(1))
                aciklama = re.sub(r"\s+", " ", aciklama).strip()

            if not (ad or uzak):
                continue
            komsular.append({
                "komsu": ad,
                "komsu_ip": ip,
                "platform": aciklama[:100],
                "capabilities": lldp_capability_duzelt(caps),
                "yerel_port": yerel,
                "uzak_port": uzak,
                "protokol": "LLDP",
            })
    return komsular


# ----------------------------------------------------------------------------
# AAA (RADIUS / TACACS+) SUNUCULARI VE ÇOKLU MAC TESPİTİ
# ----------------------------------------------------------------------------
def aaa_tekil(liste):
    """Aynı IP'yi tek kayıtta toplar; durumu bilinen kayıt, bilinmeyene tercih edilir."""
    sonuc = {}
    for k in liste:
        mevcut = sonuc.get(k["ip"])
        if mevcut is None or (mevcut["durum"] == "?" and k["durum"] != "?"):
            sonuc[k["ip"]] = k
    return list(sonuc.values())


def aaa_servers_ayristir(out):
    """
    Cisco IOS/IOS-XE 'show aaa servers' -> (radius_listesi, tacacs_listesi).
    Satır: "RADIUS: id 24, priority 1, host 10.1.1.5, auth-port 1812, ..."
           "     State: current UP|DEAD, duration ..."   (DEAD -> DOWN)
    Not: eski sürümlerde yalnızca RADIUS listelenir; TACACS+ girdisi varsa o da okunur.
    """
    radius, tacacs = [], []
    for blok in re.split(r"(?m)^(?=(?:RADIUS|TACACS\+?):[ \t]*id\b)", out):
        m = re.match(r"(RADIUS|TACACS\+?):[ \t]*id\b[^\n]*?\bhost[ \t]+([^,\s]+)", blok)
        if not m:
            continue
        durum = {"UP": "UP", "DEAD": "DOWN", "DOWN": "DOWN"}.get(
            ara(r"State:[ \t]*current[ \t]+(\w+)", blok).upper(), "?")
        kayit = {"ip": m.group(2), "durum": durum, "ayrinti": ""}
        (radius if m.group(1) == "RADIUS" else tacacs).append(kayit)
    return aaa_tekil(radius), aaa_tekil(tacacs)


def tacacs_cisco_ayristir(out):
    """
    Cisco IOS 'show tacacs'. Bu komut UP/DOWN durumu VERMEZ, yalnızca sunucu adresini ve sayaçları
    verir; bu yüzden durum '?' bırakılır (Excel'de yalnızca IP görünür).
    """
    sonuc = []
    for blok in re.split(r"(?m)^[ \t]*(?=Tacacs\+ Server\b)", out):
        if not blok.lower().lstrip().startswith("tacacs+ server"):
            continue
        baslik = blok.splitlines()[0]
        ip = (ara(r"Server address:[ \t]*(\S+)", blok)
              or ara(r"(\d{1,3}(?:\.\d{1,3}){3})", baslik)
              or ara(r"Server name:[ \t]*(\S+)", blok))
        if ip:
            sonuc.append({"ip": ip, "durum": "?", "ayrinti": ""})
    return aaa_tekil(sonuc)


def aaa_nxos_ayristir(out):
    """NX-OS 'show radius-server' / 'show tacacs-server': tanımlı sunucular (canlı durum yok)."""
    sonuc = []
    for m in re.finditer(r"(?m)^[ \t]+(\S+?):[ \t]*\n[ \t]+((?:not )?available|unavailable)\b", out, re.I):
        negatif = m.group(2).lower().startswith(("not", "un"))
        sonuc.append({"ip": m.group(1), "durum": "DOWN" if negatif else "?", "ayrinti": ""})
    return aaa_tekil(sonuc)


def aaa_exos_ayristir(out):
    """EXOS 'show radius' / 'show tacacs': 'IP address : x.x.x.x' satırları (durum yok)."""
    return aaa_tekil([{"ip": ip, "durum": "?", "ayrinti": ""}
                      for ip in re.findall(r"IP address[ \t]*:[ \t]*(\S+)", out)])


def aaa_arista_ayristir(out):
    """Arista: çalışan konfigürasyondaki 'radius-server host X' / 'tacacs-server host X' satırları."""
    radius, tacacs = [], []
    for m in re.finditer(r"(?m)^[ \t]*(radius|tacacs)-server[ \t]+host[ \t]+(\S+)", out):
        (radius if m.group(1) == "radius" else tacacs).append(
            {"ip": m.group(2), "durum": "?", "ayrinti": ""})
    return aaa_tekil(radius), aaa_tekil(tacacs)


MAC_SATIR_RE = re.compile(
    r"^[ \t]*[*+G~]?[ \t]*(\d+|All)[ \t]+((?:[0-9a-f]{4}\.){2}[0-9a-f]{4})[ \t]+(\S+)[ \t]*(.*)$",
    re.I | re.M)


def mac_tablosu_ayristir(out, son_sutun=False):
    """
    IOS / Arista ('Vlan Mac Type Ports ...') ve NX-OS ('* Vlan Mac Type age secure ntfy Port').
    Yalnızca dinamik kayıtlar. Dönüş: [(vlan, mac, port), ...]
    """
    sonuc = []
    for m in MAC_SATIR_RE.finditer(out):
        vlan, mac, tip, kalan = m.groups()
        kalan = kalan.split()
        if tip.lower() not in ("dynamic", "learn", "learned") or not kalan:
            continue
        port = kalan[-1] if son_sutun else kalan[0]
        if "," not in port:
            sonuc.append((vlan, mac.lower(), port))
    return sonuc


def fdb_exos_ayristir(out):
    """EXOS 'show fdb': 'MAC  VLAN  Age  Flags  Port'. Yalnızca dinamik (d) kayıtlar."""
    sonuc = []
    for m in re.finditer(r"(?m)^[ \t]*((?:[0-9a-f]{2}:){5}[0-9a-f]{2})[ \t]+(\S+)[ \t]+\d+[ \t]+(.+?)[ \t]+(\S+)[ \t]*$",
                         out, re.I):
        mac, vlan, flags, port = m.groups()
        if re.search(r"\bd\b", flags):
            sonuc.append((vlan, mac.lower(), port))
    return sonuc


def trunk_ayristir(out):
    """'show interfaces trunk' (IOS/Arista) ve 'show interface trunk' (NX-OS): trunking portlar."""
    return [m.group(1) for m in re.finditer(r"(?m)^(\S+)[ \t]+.*(?<![-\w])trunking\b", out)]


def arayuz_adlari_ayristir(out):
    """
    'show interfaces status' (IOS/IOS-XE/Arista) ve 'show interface status' (NX-OS): her satırın ilk sütunundaki
    arayüz adı (Gi1/0/1, Eth1/1, Et1, Po1...). Cihazda GERÇEKTEN bulunan arayüzler; stack'ten çıkarılan üyenin
    arayüzleri listede yer almaz. Komut desteklenmezse boş liste döner (doğrulama yapılmaz).
    """
    return list(dict.fromkeys(m.group(1) for m in re.finditer(r"(?m)^([A-Za-z]{2,}\d+(?:[/.:]\d+)*)\s", out)))


ARAYUZ_SATIR_RE = re.compile(
    r"^(?P<ad>[A-Za-z]{2,}\d+(?:[/.:]\d+)*)[ \t]+(?:(?P<isim>.*)[ \t]+)?"
    r"(?P<durum>connected|notconnec\w*|disabled|err-?disabled|inactive|suspended|monitoring|sfp-?absent|"
    r"xcvr-?absen\w*|noopermem|linkflap\w*|faulty)"
    r"[ \t]+(?P<vlan>in[ \t]+\S+|\S+)[ \t]+(?P<dupleks>\S+)[ \t]+(?P<hiz>\S+)(?:[ \t]+(?P<tip>.*?))?[ \t]*$",
    re.I | re.M)
# Not: isim (arayüz açıklaması) açgözlü eşleşir; böylece açıklamada 'connected' gibi sözcük geçse bile
# durum/vlan/dupleks/hız/tür sütunları satırın SONUNDAN doğru çözülür.
BAKIR_RE = re.compile(r"base-?t(?!\w)|basetx|rj-?45|copper|dac|twinax|-cu\d*|cu\d+m|-cr\d*(?!\w)|(?<![a-z])cr\d?(?![a-z])", re.I)
FIBER_RE = re.compile(r"sfp|xfp|gbic|sx|lx|lr|sr|er\d*(?!\w)|zr|fx|bx|lh|cwdm|dwdm|aoc|fib|optic|base-?[slefz]", re.I)


def hiz_mbps(metin):
    """'a-1000' -> 1000, '10G' -> 10000, 'a-100' -> 100, '2.5G' -> 2500, 'auto' / '--' -> 0 (bilinmiyor)."""
    m = re.fullmatch(r"(?:a-)?(\d+(?:\.\d+)?)([GgMm]?)(?:bps)?", metin.strip())
    if not m:
        return 0
    deger = float(m.group(1))
    return int(deger * 1000) if m.group(2).lower() == "g" else int(deger)


def ortam_sinifla(tip):
    """Modül/kablo türünden ortam: 'bakir' (RJ45, 10GBASE-T, DAC/twinax), 'fiber' (SFP/SR/LR/AOC...) veya ''."""
    t = tip.strip()
    if not t or t in ("--", "N/A", "n/a") or re.search(r"not present|no transceiver|unknown|absent", t, re.I):
        return ""
    if BAKIR_RE.search(t):
        return "bakir"
    if FIBER_RE.search(t):
        return "fiber"
    return ""


def arayuz_detaylari_ayristir(out):
    """
    'show interfaces status' satırlarından her arayüz için {'ad', 'durum', 'hiz' (Mbps; 0 = bilinmiyor), 'ortam'}.
    durum: 'connected', 'notconnect', 'disabled', 'errdisabled', ... (NX-OS'un kısaltılmış 'notconnec' yazımı dahil).
    Sütunlar: Port Name Status Vlan Duplex Speed Type (Arista'da Vlan 'in Po10' gibi iki sözcük olabilir).
    """
    sonuc = {}
    for m in ARAYUZ_SATIR_RE.finditer(out):
        sonuc.setdefault(m.group("ad"), {"ad": m.group("ad"), "durum": re.sub(r"[-\s]", "", m.group("durum").lower()),
                                         "hiz": hiz_mbps(m.group("hiz")), "ortam": ortam_sinifla(m.group("tip") or "")})
    return list(sonuc.values())


FIZIKSEL_PORT_ONEKLERI = {"Fa", "Gi", "Te", "Twe", "Fo", "Hu", "Tw", "Fi", "Et"}
JUNOS_PORT_RE = re.compile(r"(?:ge|xe|et|fe|mge|xle)-\d+/\d+/\d+")                       # ge-0/0/0 (alt arayüz '.0' değil)
HUAWEI_PORT_RE = re.compile(r"(?:XGigabitEthernet|GigabitEthernet|Ethernet|MultiGE|\d+GE|XGE|GE)\d+/\d+/\d+")


def fiziksel_port_mu(ad):
    """Anahtar portu mu? Fa/Gi/Te/Twe/Fo/Hu/Et önekli adlar sayılır. Sayılmayanlar: port-channel, Vlan, Loopback, tünel,
    alt arayüzler (Gi0/1.100), uygulama portları (AppGigabitEthernet) ve yönetim (out-of-band) portu (Gi0/0, Fa0, mgmt0)."""
    if JUNOS_PORT_RE.fullmatch(ad.strip()) or HUAWEI_PORT_RE.fullmatch(ad.strip()):
        return True
    m = re.fullmatch(r"([A-Za-z]+)(\d[\d/:]*)", port_kisalt(ad))
    return bool(m) and m.group(1) in FIZIKSEL_PORT_ONEKLERI and not re.fullmatch(r"0(/0)?", m.group(2))


def port_sayilari(arayuzler, arayuz_detay):
    """(toplam, kullanılan, ayrıştırılamayan) — fiziksel port sayıları.
    toplam: arayüz listesindeki fiziksel portlar (durum sütunu okunamasa da sayılır); kullanılan: durumu 'connected' olanlar.
    ayrıştırılamayan: listede görünüp durumu okunamayan port sayısı (kullanılan sayısı bu kadar eksik olabilir).
    Arayüz verisi yoksa (komut desteklenmiyor / çalışmadı) toplam ve kullanılan None döner (Excel'de boş kalır)."""
    adlar = {a for a in arayuzler if fiziksel_port_mu(a)}
    if not adlar:
        return None, None, 0
    durumlu = {d["ad"]: d.get("durum") for d in arayuz_detay if d["ad"] in adlar}
    return len(adlar), sum(1 for d in durumlu.values() if d == "connected"), len(adlar - set(durumlu))


def arayuz_alanlari(out):
    """Toplayıcıların döndürdüğü arayüz alanları: ad listesi (doğrulama için) ve hız/ortam ayrıntısı."""
    return {"arayuzler": arayuz_adlari_ayristir(out), "arayuz_detay": arayuz_detaylari_ayristir(out)}


ARAYUZ_BICIMI_RE = re.compile(r"[A-Za-z]{2,}\d+(?:[/.:]\d+)*")


PORT_DISLA_RE = re.compile(
    r"^(?:po|port-?channel|vl|vlan|cpu|sup|router|vx|vxlan|tu|tunnel|lo|loopback|ma|mgmt|nve|bundle)(?![a-z])",
    re.I)


def coklu_mac_bul(mac_tablosu, trunk_portlari, ag_portlari, telefon_portlari, komsu_notlari):
    """
    Uplink/downlink (trunk, port-channel, ağ cihazı komşusu olan) portlar dışındaki
    access portlardan MAC_ESIK'ten fazla MAC öğrenilenleri bulur.
    IP telefonlu portlarda (telefon + bilgisayar) TELEFON_PORT_ESIK'e kadar normal sayılır.
    """
    trunklar = {port_anahtar(p) for p in trunk_portlari}
    port_maclari = {}
    for vlan, mac, port in mac_tablosu:
        if PORT_DISLA_RE.match(port):
            continue
        anahtar = port_anahtar(port)
        if anahtar in trunklar or anahtar in ag_portlari:
            continue
        port_maclari.setdefault(port, {}).setdefault(mac, set()).add(vlan)

    sonuc = []
    for port, maclar in port_maclari.items():
        anahtar = port_anahtar(port)
        esik = max(MAC_ESIK, TELEFON_PORT_ESIK) if anahtar in telefon_portlari else MAC_ESIK
        if len(maclar) > esik:
            sonuc.append({"port": port, "sayi": len(maclar), "komsu": komsu_notlari.get(anahtar, "")})
    sonuc.sort(key=lambda r: (-r["sayi"], r["port"]))
    return sonuc


_YEREL = threading.local()      # iş parçacığı başına: o cihazda çalışmayan komutların listesi
KOMUT_HATA_RE = re.compile(
    r"%\s*(?:Invalid|Incomplete|Ambiguous|Unrecognized|Unavailable|Unknown|Authorization)\b[^\r\n]*"
    r"|Invalid (?:input|command)[^\r\n]*|Command authorization failed[^\r\n]*"
    r"|Incomplete command|Ambiguous command|Unrecognized command|^Error:[^\r\n]*", re.I | re.M)


def komut_hatasi(cikti):
    """Komut çıktısı bir hata mesajı gibi görünüyorsa (Invalid input, yetki yok vb.) o metni, yoksa '' döndürür."""
    m = KOMUT_HATA_RE.search(cikti.lstrip()[:500])
    return m.group(0).strip()[:50] if m else ""


def eksik_kaydet(komut, neden):
    """Bu cihazın 'Eksik Veri' listesine bir satır ekler (yalnızca cihaz toplama iş parçacığında etkilidir)."""
    liste = getattr(_YEREL, "eksik", None)
    if liste is not None:
        liste.append({"komut": komut, "neden": neden})


def deneysel_kontrol(komut, cikti, *degerler):
    """Deneysel platformlar: komut çıktı verdi ama beklenen alanların hiçbiri okunamadıysa sessiz kalma, Eksik Veri'ye yaz."""
    if cikti.strip() and not komut_hatasi(cikti) and not any(degerler):
        eksik_kaydet(komut, "çıktı ayrıştırılamadı (deneysel destek: biçim beklenenden farklı olabilir)")


def ek_komut(c, komut, read_timeout=120, hata_say=True):
    """Zorunlu olmayan komutlar: hata verirse boş döner, cihazın diğer verileri etkilenmez.
    Çalışmayan komut sessizce yutulmaz; o cihazın 'Eksik Veri' listesine yazılır.
    hata_say=False: çıktıdaki 'Invalid input' gibi hata metni listeye alınmaz (yedek komut denenecekse);
    zaman aşımı / bağlantı hatası yine de listeye alınır.
    hata_say="yetki": yalnızca yetki hatası listeye alınır ('Invalid input' = platform komutu desteklemiyor, normaldir)."""
    def kaydet(neden):
        eksik_kaydet(komut, neden)
    try:
        cikti = c.send_command(komut, read_timeout=read_timeout)
    except Exception as e:
        ilk = (str(e).splitlines() or [""])[0][:80]
        kaydet(type(e).__name__ + (": " + ilk if ilk else ""))
        return ""
    if hata_say == "yetki":
        hata = komut_hatasi(cikti)
        if hata and re.search(r"authori[sz]", hata, re.I):
            kaydet("komut çalışmadı (" + hata + ") - hesabın bu komuta yetkisi yok")
    elif hata_say:
        hata = komut_hatasi(cikti)
        if hata:
            kaydet("komut çalışmadı (" + hata + ") - özellik kapalı, yetki yok veya platform desteklemiyor olabilir")
    return cikti


# ---- Yazılım sürümü ve uptime ------------------------------------------------
UPTIME_BIRIM = {"year": 31536000, "week": 604800, "day": 86400, "hour": 3600, "hr": 3600,
                "minute": 60, "min": 60, "second": 1, "sec": 1}
UPTIME_RE = re.compile(r"(\d+)\s*(year|week|day|hour|hr|minute|min|second|sec)", re.I)


def uptime_saniye(metin):
    """'1 year, 23 weeks, 2 days, 3 hours, 12 minutes' / '120 day(s), 3 hour(s)' / '27 days 1 hrs 4 mins' -> saniye."""
    return sum(int(n) * UPTIME_BIRIM[b.lower()] for n, b in UPTIME_RE.findall(metin or ""))


def uptime_metni(sn):
    """Saniyeyi kısa Türkçe metne çevirir: '387 gün 3 sa', '5 sa 12 dk'."""
    gun, kalan = divmod(int(sn), 86400)
    saat, kalan = divmod(kalan, 3600)
    dk = kalan // 60
    if gun:
        return f"{gun} gün {saat} sa"
    return f"{saat} sa {dk} dk" if saat else f"{dk} dk"


def surum_uptime_cisco(version_out):
    """(yazılım sürümü, ham uptime metni). IOS/IOS-XE ve NX-OS 'show version' çıktısından."""
    if re.search(r"NX-OS|Nexus", version_out, re.I):
        return (ara(r"^[ \t]*(?:NXOS|system):[ \t]+version[ \t]+(\S+)", version_out, re.M | re.I),
                ara(r"Kernel uptime is[ \t]+(\S[^\r\n]*)", version_out, re.I))
    return (ara(r"^Cisco IOS[^\r\n]*?\bVersion[ \t]+([^\s,]+)", version_out, re.M | re.I),
            ara(r"^\S+ uptime is[ \t]+(\S[^\r\n]*)", version_out, re.M | re.I))


def surum_uptime_arista(version_out):
    return (ara(r"^Software image version:[ \t]*(\S+)", version_out, re.M | re.I),
            ara(r"^Uptime:[ \t]*(\S[^\r\n]*)", version_out, re.M | re.I))


def surum_uptime_exos(version_out, switch_out):
    return (ara(r"(?:ExtremeXOS|Switch Engine)\b[^\r\n]*?\bversion[ \t]+(\S+)", version_out, re.I),
            ara(r"System UpTime:[ \t]*(\S[^\r\n]*)", switch_out, re.I))


# ----------------------------------------------------------------------------
# PLATFORMA ÖZEL BİLGİ TOPLAYICILAR
# Her biri: {"hostname", "model", "seri", "cdp": [...], "lldp": [...]} döndürür.
# ----------------------------------------------------------------------------
# ---- Envanter derinliği: stack / modül / SFP, port-channel, VLAN ---------------------------------------
OGE_SFP_PID_RE = re.compile(r"(?:SFP|GLC|QSFP|XFP|CFP|GBIC|DWDM|CWDM|FET)", re.I)
OGE_GUC_RE = re.compile(r"power\s*supply|\bPSU?\s*\d|\bfans?\b|\bPWR\b", re.I)
OGE_MODUL_RE = re.compile(r"\bslot\b|module|line\s*card|supervisor|\bfabric\b|\bcard\b|\bFEX\b|\bsup\b|uplink", re.I)


def oge_turu(ad, aciklama, pid):
    """'show inventory' kaydını sınıflar: Stack Üyesi / Şasi / SFP / Güç Kaynağı-Fan / Modül / Diğer."""
    a = ad.strip()
    if re.fullmatch(r"(?:Switch\s*)?\d+", a, re.I):
        return "Stack Üyesi"
    if a.lower() == "chassis" or re.search(r"\bstack$", a, re.I):
        return "Şasi / Stack"
    if fiziksel_port_mu(a) or OGE_SFP_PID_RE.match(pid.strip()):
        return "SFP / Transceiver"
    if OGE_GUC_RE.search(a) or OGE_GUC_RE.search(aciklama):
        return "Güç Kaynağı / Fan"
    if OGE_MODUL_RE.search(a) or OGE_MODUL_RE.search(aciklama):
        return "Modül"
    return "Diğer"


def envanter_ogeleri_ayristir(inventory_out):
    """'show inventory' çıktısındaki TÜM kayıtlar (stack üyeleri, modüller, SFP'ler, güç kaynakları...). Ek komut gerekmez."""
    ogeler = []
    for m in ENVANTER_RE.finditer(inventory_out):
        ad, aciklama, pid, vid, sn = (m.group(g).strip() for g in ("name", "descr", "pid", "vid", "sn"))
        ogeler.append({"tur": oge_turu(ad, aciklama, pid), "ad": ad, "aciklama": aciklama, "pid": pid, "vid": vid,
                       "sn": sn, "rol": "", "durum": ""})
    return ogeler


STACK_SATIR_RE = re.compile(
    r"^[ \t]*\*?(?P<no>\d+)[ \t]+(?P<rol>Active|Standby|Member|Master)[ \t]+(?P<mac>(?:[0-9a-f]{4}\.){2}[0-9a-f]{4})[ \t]+"
    r"(?P<oncelik>\d+)[ \t]+(?:V\d+\S*[ \t]+)?(?P<durum>\S[^\r\n]*?)[ \t]*$", re.M | re.I)


def stack_durumu_ayristir(out):
    """IOS/IOS-XE 'show switch' -> {'1': {'rol': 'Active', 'durum': 'Ready'}, ...}"""
    return {m.group("no"): {"rol": m.group("rol").capitalize(), "durum": m.group("durum")} for m in STACK_SATIR_RE.finditer(out)}


PC_SATIR_RE = re.compile(r"^[ \t]*(?P<grup>\d+)[ \t]+(?P<ad>(?:Po|Port-channel)\d+)\((?P<bayrak>[^)\s]+)\)(?P<kalan>[^\r\n]*)$", re.M | re.I)
PC_UYE_RE = re.compile(r"\S+\([^)\s]+\)")


def port_channel_ayristir(out):
    """IOS 'show etherchannel summary' / NX-OS 'show port-channel summary' -> [{'ad','grup','bayrak','protokol','uyeler':[[port, bayrak]]}]"""
    sonuc, simdiki = [], None

    def isle(parcalar):
        for tok in parcalar:
            if PC_UYE_RE.fullmatch(tok):
                ad, bayrak = tok[:-1].rsplit("(", 1)
                simdiki["uyeler"].append([port_kisalt(ad), bayrak])
            elif tok.upper() in ("LACP", "PAGP", "NONE", "STATIC", "-"):
                simdiki["protokol"] = "Statik" if tok.upper() in ("-", "NONE", "STATIC") else tok.upper()
    for satir in out.splitlines():
        m = PC_SATIR_RE.match(satir)
        if m:
            simdiki = {"grup": int(m.group("grup")), "ad": port_kisalt(m.group("ad")), "bayrak": m.group("bayrak"),
                       "protokol": "", "uyeler": []}
            sonuc.append(simdiki)
            isle(m.group("kalan").split())
        elif simdiki is not None and satir[:1] in (" ", "\t") and satir.split() and all(PC_UYE_RE.fullmatch(t) for t in satir.split()):
            isle(satir.split())                         # üye listesi sonraki satıra taşmış
    return sonuc


VLAN_SATIR_RE = re.compile(r"^(?P<id>\d{1,4})[ \t]+(?P<ad>\S+)[ \t]+(?P<durum>(?:act|sus)\S*)(?:[ \t]+(?P<portlar>\S[^\r\n]*))?[ \t]*$", re.M | re.I)


def vlan_ayristir(out):
    """IOS / NX-OS 'show vlan brief' -> [{'id','ad','durum','port_sayisi'}]"""
    vlanlar, simdiki = [], None
    for satir in out.splitlines():
        m = VLAN_SATIR_RE.match(satir)
        if m:
            simdiki = {"id": int(m.group("id")), "ad": m.group("ad"), "durum": m.group("durum"), "port_sayisi": 0}
            vlanlar.append(simdiki)
            satir = m.group("portlar") or ""
        elif simdiki is None or not satir[:1] in (" ", "\t") or not re.fullmatch(r"[\w/.,\- \t]+", satir):
            continue
        simdiki["port_sayisi"] += len([p for p in re.split(r"[,\s]+", satir.strip()) if p])
    return vlanlar


def topla_cisco(c):
    version_out = c.send_command("show version", read_timeout=60)
    # Bunlardan biri başarısız olsa bile cihazın diğer verileri kaybolmasın; eksik komut 'Eksik Veri'ye yazılır.
    # (show inventory: eski cihazlarda yok; model/seri show version'dan da bulunur -> hata metni sayılmaz)
    inventory_out = ek_komut(c, "show inventory", read_timeout=60, hata_say=False)
    cdp_out = ek_komut(c, "show cdp neighbors detail", read_timeout=60)
    lldp_out = ek_komut(c, "show lldp neighbors detail", read_timeout=60)
    model, seri = model_ve_seri_bul(inventory_out, version_out)
    surum, uptime_ham = surum_uptime_cisco(version_out)
    nx = bool(re.search(r"NX-OS|Nexus", version_out, re.I))

    # Envanter derinliği. Stack/modül/SFP kayıtları zaten çekilen 'show inventory'den gelir (ek komut yok).
    ogeler, port_channel, vlanlar = envanter_ogeleri_ayristir(inventory_out), [], []
    if DERIN_TARAMA:
        if not nx and sum(1 for o in ogeler if o["tur"] == "Stack Üyesi") >= 2:          # 'show switch' yalnızca stack'te
            stack = stack_durumu_ayristir(ek_komut(c, "show switch", hata_say="yetki"))
            for o in ogeler:
                bilgi = stack.get(re.sub(r"\D", "", o["ad"])) if o["tur"] == "Stack Üyesi" else None
                if bilgi:
                    o["rol"], o["durum"] = bilgi["rol"], bilgi["durum"]
        port_channel = port_channel_ayristir(ek_komut(
            c, "show port-channel summary" if nx else "show etherchannel summary", hata_say="yetki"))
        vlanlar = vlan_ayristir(ek_komut(c, "show vlan brief", hata_say="yetki"))

    if nx:
        radius = aaa_nxos_ayristir(ek_komut(c, "show radius-server"))
        tacacs = aaa_nxos_ayristir(ek_komut(c, "show tacacs-server"))
        macler = mac_tablosu_ayristir(ek_komut(c, "show mac address-table dynamic"), son_sutun=True)
        trunklar = trunk_ayristir(ek_komut(c, "show interface trunk"))
        arayuz_out = ek_komut(c, "show interface status")
    else:
        radius, aaa_tacacs = aaa_servers_ayristir(ek_komut(c, "show aaa servers"))
        tacacs = aaa_tekil(aaa_tacacs + tacacs_cisco_ayristir(ek_komut(c, "show tacacs")))
        mac_out = ek_komut(c, "show mac address-table dynamic", hata_say=False)
        if komut_hatasi(mac_out):                          # eski IOS: show mac-address-table
            mac_out = ek_komut(c, "show mac-address-table dynamic")
        macler = mac_tablosu_ayristir(mac_out)
        trunklar = trunk_ayristir(ek_komut(c, "show interfaces trunk"))
        arayuz_out = ek_komut(c, "show interfaces status")

    return {
        "hostname": c.base_prompt,
        "model": model,
        "seri": seri,
        "surum": surum, "uptime_ham": uptime_ham,
        "cdp": cdp_komsulari_ayristir(cdp_out),
        "lldp": lldp_cisco_ayristir(lldp_out),
        "radius": radius, "tacacs": tacacs,
        "mac_tablosu": macler, "trunk_portlari": trunklar,
        "ogeler": ogeler, "port_channel": port_channel, "vlanlar": vlanlar,
        **arayuz_alanlari(arayuz_out),
    }


def topla_arista(c):
    version_out = c.send_command("show version", read_timeout=60)
    lldp_out = ek_komut(c, "show lldp neighbors detail", read_timeout=60)
    surum, uptime_ham = surum_uptime_arista(version_out)

    # "Arista DCS-7050TX-64-F" (ilk satır)  /  "Serial number:  JPE12345678"
    model = ara(r"^[ \t]*Arista[ \t]+(\S+)", version_out)
    seri = ara(r"Serial number:[ \t]*(\S+)", version_out, re.I)
    radius, tacacs = aaa_arista_ayristir(ek_komut(c, "show running-config | include server host"))
    return {
        "hostname": c.base_prompt,
        "model": model,
        "seri": seri,
        "surum": surum, "uptime_ham": uptime_ham,
        "cdp": [],
        "lldp": lldp_arista_exos_ayristir(lldp_out),
        "radius": radius, "tacacs": tacacs,
        "mac_tablosu": mac_tablosu_ayristir(ek_komut(c, "show mac address-table dynamic")),
        "trunk_portlari": trunk_ayristir(ek_komut(c, "show interfaces trunk")),
        **arayuz_alanlari(ek_komut(c, "show interfaces status")),
    }


def topla_exos(c):
    version_out = c.send_command("show version", read_timeout=60)
    switch_out = c.send_command("show switch", read_timeout=60)
    lldp_out = ek_komut(c, "show lldp neighbors detailed", read_timeout=60)
    surum, uptime_ham = surum_uptime_exos(version_out, switch_out)

    # Tek cihaz: "Switch : 800992-01-03 2011G-00108 Rev 03 ..."
    # Stack     : "Slot-1 : 800617-00-00 1443G-00572 Rev 0.0 ..." (her üye için bir satır)
    seriler = [m.group(1) for m in
               re.finditer(r"^[ \t]*(?:Switch|Slot-\d+)[ \t]*:[ \t]*\S+[ \t]+(\S+)[ \t]+Rev\b",
                           version_out, re.M)]

    model = ara(r"System Type:[ \t]*(\S[^\r\n]*)", switch_out)
    if not model or "stack" in model.lower():
        # Stack'te 'show switch' model yerine "X (Stack)" yazar; üyelerin tipi 'show slot'tan alınır
        slot_out = c.send_command("show slot", read_timeout=60)
        tipler = [m.group(1) for m in
                  re.finditer(r"^[ \t]*Slot-\d+[ \t]+(\S+)[ \t]+\S+[ \t]+\S+[ \t]+\d+", slot_out, re.M)]
        if tipler:
            model = "; ".join(tipler)

    hostname = ara(r"SysName:[ \t]*(\S[^\r\n]*)", switch_out)
    if not hostname:
        hostname = re.sub(r"^Slot-\d+\s+", "", c.base_prompt)

    return {
        "hostname": hostname,
        "model": model,
        "seri": "; ".join(seriler),
        "surum": surum, "uptime_ham": uptime_ham,
        "cdp": [],
        "lldp": lldp_arista_exos_ayristir(lldp_out),
        "radius": aaa_exos_ayristir(ek_komut(c, "show radius")),
        "tacacs": aaa_exos_ayristir(ek_komut(c, "show tacacs")),
        "mac_tablosu": fdb_exos_ayristir(ek_komut(c, "show fdb")),
        "trunk_portlari": [],
    }


# Netmiko sürücü adı -> (Excel'de görünen ad, toplayıcı fonksiyon)
# ---- DENEYSEL: Juniper Junos ve Huawei VRP (envanter + port sayısı; komşuluk/harita henüz yok) -------------
# Çıktı biçimleri gerçek cihazla doğrulanmamıştır. Okunamayan alan boş bırakılır ve Eksik Veri'ye yazılır.
DENEYSEL_TIPLER = {"Juniper Junos", "Huawei VRP"}
JUNOS_PORT_SATIR_RE = re.compile(r"^(?P<ad>(?:ge|xe|et|fe|mge|xle)-\d+/\d+/\d+)[ \t]+(?P<admin>up|down)[ \t]+(?P<link>up|down)\b", re.M)


def junos_uptime_ayristir(out):
    """'10:00AM  up 121 days,  2:00, 1 user' -> '121 days, 2 hours, 0 minutes' (ortak uptime_saniye biçimi)."""
    m = re.search(r"\bup\s+(?:(\d+)\s+days?,\s*)?(?:(\d+):(\d+)|(\d+)\s+mins?|(\d+)\s+hrs?)", out)
    if not m:
        return ""
    gun, sa, dk, dk2, sa2 = m.groups()
    return f"{int(gun or 0)} days, {int(sa or sa2 or 0)} hours, {int(dk or dk2 or 0)} minutes"


def junos_arayuz_ayristir(out):
    """'show interfaces terse': alt arayüzsüz (ge-0/0/0) fiziksel portlar; Link up = kullanılan."""
    detay = [{"ad": m.group("ad"), "durum": "connected" if m.group("link") == "up" else
              ("disabled" if m.group("admin") == "down" else "notconnect"), "hiz": 0, "ortam": ""}
             for m in JUNOS_PORT_SATIR_RE.finditer(out)]
    return {"arayuzler": [d["ad"] for d in detay], "arayuz_detay": detay}


def huawei_arayuz_ayristir(out):
    """'display interface brief': ilk sütun arayüz adı, ikincisi PHY durumu (up / down / *down = yönetimsel kapalı)."""
    detay = []
    for satir in out.splitlines():
        p = satir.split()
        if len(p) >= 2 and fiziksel_port_mu(p[0]):
            durum = "connected" if p[1].lower() == "up" else ("disabled" if p[1].startswith("*") else "notconnect")
            detay.append({"ad": p[0], "durum": durum, "hiz": 0, "ortam": ""})
    return {"arayuzler": [d["ad"] for d in detay], "arayuz_detay": detay}


def topla_junos(c):
    version_out = c.send_command("show version", read_timeout=60)
    donanim_out = ek_komut(c, "show chassis hardware", read_timeout=60)
    uptime_out = ek_komut(c, "show system uptime")
    arayuz_out = ek_komut(c, "show interfaces terse", read_timeout=120)
    seri = ara(r"^Chassis[ \t]+(\S+)", donanim_out)
    uptime_ham = junos_uptime_ayristir(uptime_out)
    arayuz = junos_arayuz_ayristir(arayuz_out)
    deneysel_kontrol("show chassis hardware", donanim_out, seri)
    deneysel_kontrol("show system uptime", uptime_out, uptime_ham)
    deneysel_kontrol("show interfaces terse", arayuz_out, arayuz["arayuzler"])
    return {
        "hostname": ara(r"^Hostname:[ \t]*(\S+)", version_out) or c.base_prompt,
        "model": ara(r"^Model:[ \t]*(\S+)", version_out, re.M | re.I),
        "seri": seri,
        "surum": ara(r"^Junos:[ \t]*(\S+)", version_out, re.M | re.I),
        "uptime_ham": uptime_ham,
        "cdp": [], "lldp": [], "radius": [], "tacacs": [], "mac_tablosu": [], "trunk_portlari": [],
        **arayuz,
    }


def topla_huawei(c):
    version_out = c.send_command("display version", read_timeout=60)
    esn_out = ek_komut(c, "display esn")
    arayuz_out = ek_komut(c, "display interface brief", read_timeout=120)
    m = re.search(r"^[ \t]*Huawei[ \t]+(?P<model>\S+)[^\r\n]*?\buptime is[ \t]+(?P<uptime>[^\r\n]+)", version_out, re.M | re.I)
    vm = re.search(r"VRP \(R\) software, Version[ \t]+(?P<surum>\S+)[ \t]*(?:\((?P<yapi>[^)]*)\))?", version_out, re.I)
    yapi = re.search(r"V\d{3}R\d{3}\S*", vm.group("yapi") or "") if vm else None
    surum = (vm.group("surum") + (f" ({yapi.group(0)})" if yapi else "")) if vm else ""
    seri = ara(r"^[ \t]*ESN[^:\r\n]*:[ \t]*(\S+)", esn_out, re.M | re.I)
    arayuz = huawei_arayuz_ayristir(arayuz_out)
    deneysel_kontrol("display version", version_out, m, surum)
    deneysel_kontrol("display esn", esn_out, seri)
    deneysel_kontrol("display interface brief", arayuz_out, arayuz["arayuzler"])
    return {
        "hostname": c.base_prompt,
        "model": m.group("model") if m else "",
        "seri": seri, "surum": surum,
        "uptime_ham": m.group("uptime").strip() if m else "",
        "cdp": [], "lldp": [], "radius": [], "tacacs": [], "mac_tablosu": [], "trunk_portlari": [],
        **arayuz,
    }


SURUCULER = {
    "cisco_ios":    ("Cisco IOS / IOS-XE", topla_cisco),
    "cisco_nxos":   ("Cisco NX-OS", topla_cisco),
    "arista_eos":   ("Arista EOS", topla_arista),
    "extreme_exos": ("Extreme EXOS", topla_exos),
    "juniper_junos": ("Juniper Junos", topla_junos),      # deneysel
    "huawei":        ("Huawei VRP", topla_huawei),        # deneysel
}


def cihaz_bilgisi_topla(ip, credentials):
    """Dönüş: (bilgi_dict, hata_mesaji). Tüm gruplar toplamında aynı anda en fazla --threads cihaz işlenir."""
    with SSH_SEMAFOR:
        IS_DURUMU[str(ip)] = (threading.get_ident(), sayac())
        try:
            return _cihaz_bilgisi_topla_ic(ip, credentials)
        finally:
            IS_DURUMU.pop(str(ip), None)


def _cihaz_bilgisi_topla_ic(ip, credentials):
    """Dönüş: (bilgi_dict, hata_mesaji). Başarılıysa hata None'dır."""
    _YEREL.eksik = []
    baglanti, surucu, hata = ssh_baglan(ip, credentials)
    if baglanti is None:
        return None, hata

    tip_adi, toplayici = SURUCULER[surucu]
    if HAM_KAYIT is not None:
        baglanti = KayitliBaglanti(baglanti)
    try:
        # Kullanıcı '>' modunda gelirse enable'a geç (EXOS'ta enable yoktur, sorun olmaz)
        try:
            if not baglanti.check_enable_mode():
                baglanti.enable()
        except Exception:
            pass                       # enable kavramı olmayan sürücülerde (Junos, Huawei, EXOS) sorun değildir

        veri = toplayici(baglanti)
        eksik = list(getattr(_YEREL, "eksik", None) or [])
        uptime_sn = uptime_saniye(veri.get("uptime_ham", ""))
        port_toplam, port_kullanilan, port_atlanan = port_sayilari(veri.get("arayuzler", []), veri.get("arayuz_detay", []))
        if port_atlanan:
            eksik.append({"komut": "show interface(s) status",
                          "neden": f"{port_atlanan} port satırı ayrıştırılamadı; kullanılan port sayısı eksik olabilir"})

        cdp, lldp = veri["cdp"], veri["lldp"]

        # Port sınıflandırması: ağ cihazı komşusu olan portlar uplink/downlink sayılır
        tum_komsular = list(cdp) + list(lldp)
        ag_portlari, telefon_portlari, komsu_notlari = set(), set(), {}
        for k in tum_komsular:
            if not k["yerel_port"]:
                continue
            anahtar = port_anahtar(k["yerel_port"])
            if komsu_degerlendir(k)[0]:
                ag_portlari.add(anahtar)
            else:
                komsu_notlari[anahtar] = k["komsu"] + (" - " + k["platform"][:30] if k["platform"] else "")
                if re.search(r"phone", k["capabilities"] + " " + k["platform"], re.I):
                    telefon_portlari.add(anahtar)
        coklu = coklu_mac_bul(veri.get("mac_tablosu", []), veri.get("trunk_portlari", []),
                              ag_portlari, telefon_portlari, komsu_notlari)

        haric = []
        if SADECE_SWITCH_KOMSULARI:
            def ayir(liste):
                kalan = []
                for k in liste:
                    ag, neden = komsu_degerlendir(k)
                    if ag:
                        kalan.append(k)
                    else:
                        haric.append(dict(k, neden=neden))
                return kalan
            cdp, lldp = ayir(cdp), ayir(lldp)
        # Aynı komşu CDP ve LLDP'den geldiyse bir kez listele
        haric = list({(port_anahtar(k["yerel_port"]), kisa_ad(k["komsu"])): k for k in haric}.values())

        return {
            "hostname": veri["hostname"],
            "ip": str(ip),
            "model": veri["model"],
            "seri": veri["seri"],
            "port_toplam": port_toplam, "port_kullanilan": port_kullanilan,
            "surum": veri.get("surum", ""),
            "uptime": uptime_metni(uptime_sn) if uptime_sn else veri.get("uptime_ham", ""),
            # Açılış anı = şimdi - uptime: sonraki taramada 'cihaz yeniden başladı mı' buradan anlaşılır
            "acilis": (datetime.now() - timedelta(seconds=uptime_sn)).isoformat(timespec="seconds") if uptime_sn else "",
            "eksik": eksik,
            "tip": tip_adi,
            "komsular": komsulari_birlestir(cdp, lldp),
            "haric_komsular": haric,
            "radius": veri.get("radius", []),
            "tacacs": veri.get("tacacs", []),
            "coklu_mac": coklu,
            "arayuzler": veri.get("arayuzler", []),
            "arayuz_detay": veri.get("arayuz_detay", []),
            "ogeler": veri.get("ogeler", []), "port_channel": veri.get("port_channel", []), "vlanlar": veri.get("vlanlar", []),
            "diger_ipler": [],
        }, None
    except Exception as e:
        return None, f"Veri toplama hatası: {type(e).__name__}: {e}"
    finally:
        _YEREL.eksik = None
        try:
            baglanti.disconnect()
        except Exception:
            pass


# ----------------------------------------------------------------------------
# EXCEL ÇIKTISI
# ----------------------------------------------------------------------------
FONT = "Arial"
BASLIK_FONT = Font(name=FONT, bold=True, color="FFFFFF", size=10)
BASLIK_DOLGU = PatternFill("solid", start_color="1F4E78")
HUCRE_FONT = Font(name=FONT, size=10)


def sayfa_yaz(ws, basliklar, satirlar):
    ws.append(basliklar)
    for satir in satirlar:
        ws.append(satir)

    for hucre in ws[1]:
        hucre.font = BASLIK_FONT
        hucre.fill = BASLIK_DOLGU
        hucre.alignment = Alignment(vertical="center")
    for satir in ws.iter_rows(min_row=2):
        for hucre in satir:
            hucre.font = HUCRE_FONT
            hucre.alignment = Alignment(wrap_text=True, vertical="top")

    # Sütun genişliklerini içeriğe göre ayarla
    for i, kolon in enumerate(ws.columns, start=1):
        en_uzun = max(
            (len(l) for h in kolon for l in str(h.value or "").split("\n")),
            default=10,
        )
        ws.column_dimensions[get_column_letter(i)].width = min(max(en_uzun + 3, 12), 60)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def komsu_metni(k):
    """Envanter sayfasındaki komşu satırı:
    'SW2 (10.1.1.2) | Gi1/0/1 -> Te1/1/1 [CDP+LLDP]'  (yerel port -> komşunun portu)"""
    metin = k["komsu"]
    if k["komsu_ip"]:
        metin += " (" + k["komsu_ip"] + ")"
    if k["yerel_port"] or k["uzak_port"]:
        metin += " | " + (port_kisalt(k["yerel_port"]) or "?") + " -> " + (port_kisalt(k["uzak_port"]) or "?")
    if k.get("protokol"):
        metin += " [" + k["protokol"] + "]"
    return metin


def aaa_metni(liste):
    """'10.1.1.5 : UP' satırları. Durum bilinmiyorsa (UP/DOWN verisi yoksa) yalnızca IP yazılır."""
    return "\n".join(k["ip"] if k["durum"] == "?" else k["ip"] + " : " + k["durum"] for k in liste)


def coklu_mac_metni(liste):
    """'Gi1/0/12 (3 MAC) [esxi-01 - VMware ESX]' satırları."""
    return "\n".join(port_kisalt(r["port"]) + " (" + str(r["sayi"]) + " MAC)" + (" [" + r["komsu"] + "]" if r["komsu"] else "")
                     for r in liste)


def eksik_metni(liste):
    """Envanter sayfasındaki 'Eksik Veri' hücresi: çalışmayan komutların adları."""
    return "; ".join(e["komut"] for e in liste)


# Sayfa başlıkları ve satır oluşturucular: grup dosyası ile toplu dosya AYNI tanımı kullanır (sütunlar ayrışmaz).
ENVANTER_BASLIK = [
    "Hostname", "IP Adresi", "Model", "Seri No", "Toplam Port", "Kullanılan Port", "Yazılım Sürümü", "Uptime",
    "Cihaz Tipi", "Bulunma Şekli",
    "Komşu Switch'ler (Yerel Port -> Komşu Port) [Protokol]",
    "RADIUS Sunucuları (IP : Durum)", "TACACS+ Sunucuları (IP : Durum)",
    "Birden Fazla MAC Olan Access Portlar", "Aynı Cihazın Diğer IP'leri", "Eksik Veri (Çalışmayan Komutlar)"]
KOMSU_BASLIK = ["Cihaz Hostname", "Cihaz IP", "Yerel Port", "Komşu Hostname", "Komşu IP",
                "Komşu Port", "Komşu Platform", "Komşu Capabilities", "Protokol"]
BASARISIZ_BASLIK = ["IP Adresi", "Neden"]
DEGISIKLIK_BASLIK = ["Tür", "Cihaz / Bağlantı", "Önceki", "Şimdi", "Not"]
HARIC_BASLIK = ["Cihaz Hostname", "Cihaz IP", "Yerel Port", "Komşu Hostname", "Komşu IP", "Komşu Port",
                "Komşu Platform", "Komşu Capabilities", "Protokol", "Neden Hariç"]
EKSIK_BASLIK = ["Cihaz Hostname", "Cihaz IP", "Komut", "Neden"]
OGE_BASLIK = ["Cihaz Hostname", "Cihaz IP", "Tür", "Ad", "Açıklama", "Model (PID)", "VID", "Seri No", "Stack Rolü", "Stack Durumu"]
PC_BASLIK = ["Cihaz Hostname", "Cihaz IP", "Port-Channel", "Katman", "Durum", "Protokol", "Üye Sayısı", "Aktif Üye (P)", "Üyeler"]
VLAN_BASLIK = ["Cihaz Hostname", "Cihaz IP", "VLAN ID", "VLAN Adı", "Durum", "Port Sayısı"]


def envanter_satiri(c):
    return [
        c["hostname"], c["ip"], c["model"], c["seri"], c.get("port_toplam"), c.get("port_kullanilan"),
        c.get("surum", ""), c.get("uptime", ""), c["tip"], c.get("kaynak", ""),
        "\n".join(komsu_metni(k) for k in c["komsular"]),
        aaa_metni(c.get("radius", [])),
        aaa_metni(c.get("tacacs", [])),
        coklu_mac_metni(c.get("coklu_mac", [])),
        ", ".join(c["diger_ipler"]),
        eksik_metni(c.get("eksik", [])),
    ]


def komsu_satirlari(c):
    return [[c["hostname"], c["ip"], port_kisalt(k["yerel_port"]), k["komsu"], k["komsu_ip"],
             port_kisalt(k["uzak_port"]), k["platform"], k["capabilities"], k["protokol"]]
            for k in c["komsular"]]


def haric_satirlari(c):
    return [[c["hostname"], c["ip"], port_kisalt(k["yerel_port"]), k["komsu"], k["komsu_ip"], port_kisalt(k["uzak_port"]),
             k["platform"], k["capabilities"], k["protokol"], k["neden"]]
            for k in c.get("haric_komsular", [])]


def eksik_satirlari(c):
    return [[c["hostname"], c["ip"], e["komut"], e["neden"]] for e in c.get("eksik", [])]


def oge_satirlari(c):
    return [[c["hostname"], c["ip"], o["tur"], port_kisalt(o["ad"]) if o["tur"] == "SFP / Transceiver" else o["ad"],
             o["aciklama"], o["pid"], o["vid"], o["sn"], o["rol"], o["durum"]]
            for o in c.get("ogeler", [])]


def pc_durum(bayrak):
    return "Down" if "D" in bayrak else ("Aktif" if "U" in bayrak else bayrak)


def pc_satirlari(c):
    return [[c["hostname"], c["ip"], p["ad"], "L3" if "R" in p["bayrak"] else ("L2" if "S" in p["bayrak"] else ""),
             pc_durum(p["bayrak"]), p["protokol"], len(p["uyeler"]), sum(1 for _, b in p["uyeler"] if b == "P"),
             ", ".join(f"{ad}({b})" for ad, b in p["uyeler"])]
            for p in c.get("port_channel", [])]


def vlan_satirlari(c):
    return [[c["hostname"], c["ip"], v["id"], v["ad"], v["durum"], v["port_sayisi"]] for v in c.get("vlanlar", [])]


def excel_kaydet(dosya, cihazlar, basarisizlar, degisiklikler=None):
    wb = Workbook()

    # Sayfa 1: Envanter
    ws = wb.active
    ws.title = "Envanter"
    sayfa_yaz(ws, ENVANTER_BASLIK, [envanter_satiri(c) for c in cihazlar])

    # Sayfa 2: Komşuluk detayı (her komşu ayrı satır)
    sayfa_yaz(wb.create_sheet("Komşular"), KOMSU_BASLIK, [r for c in cihazlar for r in komsu_satirlari(c)])

    # Envanter derinliği: stack üyeleri / modüller / SFP'ler, port-channel'lar, VLAN'lar
    sayfa_yaz(wb.create_sheet("Stack-Modül-SFP"), OGE_BASLIK, [r for c in cihazlar for r in oge_satirlari(c)])
    sayfa_yaz(wb.create_sheet("Port-Channel"), PC_BASLIK, [r for c in cihazlar for r in pc_satirlari(c)])
    sayfa_yaz(wb.create_sheet("VLAN"), VLAN_BASLIK, [r for c in cihazlar for r in vlan_satirlari(c)])

    # Sayfa 3: Bağlanılamayanlar
    sayfa_yaz(wb.create_sheet("Başarısız"), BASARISIZ_BASLIK, [[ip, neden] for ip, neden in basarisizlar])

    # Sayfa 4: Önceki taramaya göre değişiklikler
    sayfa_yaz(wb.create_sheet("Değişiklikler"), DEGISIKLIK_BASLIK, degisiklikler or [])

    # Sayfa 5: Ağ cihazı olmadığı için haritaya/envantere alınmayan komşular (kontrol için)
    sayfa_yaz(wb.create_sheet("Hariç Tutulan Komşular"), HARIC_BASLIK, [r for c in cihazlar for r in haric_satirlari(c)])

    # Sayfa 6: Cihazda çalışmayan / hata veren komutlar (bu cihazların raporu eksik veri içerebilir)
    sayfa_yaz(wb.create_sheet("Eksik Veri"), EKSIK_BASLIK, [r for c in cihazlar for r in eksik_satirlari(c)])

    wb.save(dosya)


# ----------------------------------------------------------------------------
# TOPLU EXCEL: tüm grupların envanteri tek dosyada
# ----------------------------------------------------------------------------
EXCEL_MAKS_SATIR = 1048576      # Excel'in sayfa başına satır sınırı (başlık dahil)
OZET_BASLIK = ["Grup (Etiket)", "Network'ler", "SSH Açık IP", "Envanterdeki Cihaz", "Başarısız",
               "Komşu Keşfiyle Bulunan", "Eksik Veri Olan Cihaz", "Cihaz Türleri", "Süre (sn)",
               "Excel Dosyası", "Harita Dosyası", "Hata"]


def toplu_satirlar(cihazlar, basarisizlar, degisiklikler):
    """Bir grubun toplu Excel'e girecek satırları. Yalnızca düz metin listeleri döner: grup bittiğinde cihaz
    sözlükleri (arayüz ayrıntıları dahil) serbest kalır, 600 networklük taramada bellek şişmez."""
    return {
        "envanter": [envanter_satiri(c) for c in cihazlar],
        "komsu": [r for c in cihazlar for r in komsu_satirlari(c)],
        "basarisiz": [[ip, neden] for ip, neden in basarisizlar],
        "degisiklik": [list(r) for r in (degisiklikler or [])],
        "haric": [r for c in cihazlar for r in haric_satirlari(c)],
        "eksik": [r for c in cihazlar for r in eksik_satirlari(c)],
        "ogeler": [r for c in cihazlar for r in oge_satirlari(c)],
        "pc": [r for c in cihazlar for r in pc_satirlari(c)],
        "vlan": [r for c in cihazlar for r in vlan_satirlari(c)],
        "eksikli_cihaz": sum(1 for c in cihazlar if c.get("eksik")),
    }


def kolon_genislikleri(basliklar, satirlar):
    """sayfa_yaz ile aynı kural (en uzun satır + 3, 12..60 arası), ama tek geçişte ve akışlı yazım için önceden."""
    en = [max((len(l) for l in str(b).split("\n")), default=0) for b in basliklar]
    for satir in satirlar:
        for i, v in enumerate(satir):
            if v:
                t = v if isinstance(v, str) else str(v)
                u = max(map(len, t.split("\n"))) if "\n" in t else len(t)
                if u > en[i]:
                    en[i] = u
    return [min(max(e + 3, 12), 60) for e in en]


def toplu_sayfa_yaz(wb, ad, basliklar, satirlar):
    """Akışlı (write-only) çalışma kitabına biçimli bir sayfa yazar. Dönüş: Excel satır sınırı yüzünden kesildi mi."""
    from openpyxl.cell import WriteOnlyCell
    kesildi = len(satirlar) > EXCEL_MAKS_SATIR - 1
    if kesildi:
        satirlar = satirlar[:EXCEL_MAKS_SATIR - 1]
    ws = wb.create_sheet(ad)
    for i, g in enumerate(kolon_genislikleri(basliklar, satirlar), start=1):
        ws.column_dimensions[get_column_letter(i)].width = g
    ws.freeze_panes = "A2"
    baslik = []
    for b in basliklar:
        h = WriteOnlyCell(ws, value=b)
        h.font, h.fill, h.alignment = BASLIK_FONT, BASLIK_DOLGU, Alignment(vertical="center")
        baslik.append(h)
    ws.append(baslik)
    hizala = Alignment(wrap_text=True, vertical="top")
    for satir in satirlar:
        hucreler = []
        for v in satir:
            if isinstance(v, str) and len(v) > 32000:            # Excel hücre sınırı 32767 karakter
                v = v[:32000] + "..."
            h = WriteOnlyCell(ws, value=v)
            h.font, h.alignment = HUCRE_FONT, hizala
            hucreler.append(h)
        ws.append(hucreler)
    ws.auto_filter.ref = f"A1:{get_column_letter(len(basliklar))}{len(satirlar) + 1}"
    return kesildi


def toplu_excel_kaydet(dosya, sonuclar, baslangic=None, kismi=False):
    """Tüm grupların envanterini tek Excel'de birleştirir (grup sırası = networks.txt sırası).
    Her sayfanın ilk sütunu 'Grup (Etiket)'tir. 'Tüm Envanter' sayfasında aynı cihaz (hostname + seri) birden
    fazla grupta görüldüyse son sütunda diğer gruplar yazılır (çift sayımı fark etmek için).
    Dönüş: {'cihaz': satır sayısı, 'benzersiz': tekil cihaz sayısı, 'kesilen': [sayfa adları]}"""
    gruplar = [r for r in sonuclar if r.get("satirlar")]
    gorulen = {}                                  # (hostname, seri) -> görüldüğü gruplar
    for r in gruplar:
        for sat in r["satirlar"]["envanter"]:
            if sat[3]:                            # seri boşsa eşleştirme yapılmaz (aynı varsayılan hostname'ler yanıltır)
                gorulen.setdefault((str(sat[0]).lower(), sat[3]), []).append(r["etiket"])

    def grupla(anahtar):
        return [[r["etiket"]] + sat for r in gruplar for sat in r["satirlar"][anahtar]]

    envanter = []
    for r in gruplar:
        for sat in r["satirlar"]["envanter"]:
            diger = [e for e in gorulen.get((str(sat[0]).lower(), sat[3]), []) if e != r["etiket"]] if sat[3] else []
            envanter.append([r["etiket"]] + sat + ["; ".join(diger)])
    benzersiz = len(gorulen) + sum(1 for r in gruplar for sat in r["satirlar"]["envanter"] if not sat[3])

    ozet = [[r["etiket"], r.get("networkler", ""), r.get("ssh_acik", 0), r["cihaz"], r["basarisiz"], r.get("kesif", 0),
             r["satirlar"]["eksikli_cihaz"] if r.get("satirlar") else 0, r.get("turler", ""), r.get("sure", 0),
             os.path.basename(r.get("excel", "")), os.path.basename(r.get("html", "")), r.get("hata", "")]
            for r in sonuclar]
    toplam = lambda i: sum(o[i] for o in ozet if isinstance(o[i], (int, float)))
    ozet.append(["TOPLAM", "", toplam(2), toplam(3), toplam(4), toplam(5), toplam(6), "", toplam(8), "", "", ""])
    ozet.append(["Benzersiz cihaz (aynı hostname + seri bir kez sayılır)", "", "", benzersiz, "", "", "", "", "", "", "", ""])
    ozet.append([""] * 12)
    ozet.append(["Program", f"{PROGRAM_ADI} v{PROGRAM_SURUMU}"] + [""] * 10)
    if baslangic:
        ozet.append(["Tarama başlangıcı", f"{baslangic:%Y-%m-%d %H:%M:%S}"] + [""] * 10)
    if kismi:
        ozet.append(["UYARI", "Tarama yarıda kesildi: bu dosya yalnızca tamamlanan grupları içerir."] + [""] * 10)

    wb = Workbook(write_only=True)
    wb.properties.creator = f"{PROGRAM_ADI} v{PROGRAM_SURUMU}"
    wb.properties.title = "Tüm Envanter"
    sayfalar = [
        ("Özet", OZET_BASLIK, ozet),
        ("Tüm Envanter", ["Grup (Etiket)"] + ENVANTER_BASLIK + ["Başka Gruplarda da Görüldü"], envanter),
        ("Komşular", ["Grup (Etiket)"] + KOMSU_BASLIK, grupla("komsu")),
        ("Stack-Modül-SFP", ["Grup (Etiket)"] + OGE_BASLIK, grupla("ogeler")),
        ("Port-Channel", ["Grup (Etiket)"] + PC_BASLIK, grupla("pc")),
        ("VLAN", ["Grup (Etiket)"] + VLAN_BASLIK, grupla("vlan")),
        ("Başarısız", ["Grup (Etiket)"] + BASARISIZ_BASLIK, grupla("basarisiz")),
        ("Değişiklikler", ["Grup (Etiket)"] + DEGISIKLIK_BASLIK, grupla("degisiklik")),
        ("Hariç Tutulan Komşular", ["Grup (Etiket)"] + HARIC_BASLIK, grupla("haric")),
        ("Eksik Veri", ["Grup (Etiket)"] + EKSIK_BASLIK, grupla("eksik")),
    ]
    kesilen = [ad for ad, baslik, satirlar in sayfalar if toplu_sayfa_yaz(wb, ad, baslik, satirlar)]
    wb.save(dosya)
    return {"cihaz": len(envanter), "benzersiz": benzersiz, "kesilen": kesilen}


# ----------------------------------------------------------------------------
# TOPOLOJİ HARİTASI (tek dosyalık, internet gerektirmeyen etkileşimli HTML)
# ----------------------------------------------------------------------------
def port_bilinmiyor(p):
    """Boş veya MAC adresi gibi, gerçek port adı olmayan değerler."""
    p = p.strip()
    return (not p) or bool(re.fullmatch(
        r"(?:[0-9a-f]{4}\.){2}[0-9a-f]{4}|(?:[0-9a-f]{2}[:\-]){5}[0-9a-f]{2}", p, re.I))


def topoloji_olustur(cihazlar, basarisizlar=()):
    """
    Envanterden düğüm/bağlantı grafiği üretir.
    - Komşu, envanterdeki bir cihazla IP'si veya hostname'i ile eşleştirilir;
      eşleşmezse "Envanterde yok" düğümü olarak eklenir.
    - İki cihazın aynı linki karşılıklı bildirmesi tek bağlantıya indirgenir.
    - İki cihaz arasındaki paralel linkler tek çizgide (×N) toplanır.
    - basarisizlar [(ip, neden)]: erişilemeyen cihazlar 'Erişilemedi' (kırmızı) olarak eklenir;
      CDP/LLDP'de komşu olarak görülenler bağlantılarıyla, görülmeyenler tek başına gösterilir.
    """
    dugumler, ad_idx, ip_idx = {}, {}, {}
    for c in cihazlar:
        dugumler[c["ip"]] = {"id": c["ip"], "label": c["hostname"], "ip": c["ip"],
                             "model": c["model"], "seri": c["seri"], "tip": c["tip"],
                             "surum": c.get("surum", ""), "uptime": c.get("uptime", ""),
                             "eksik": [e["komut"] + ": " + e["neden"] for e in c.get("eksik", [])],
                             "envanter": True}
        ad_idx[kisa_ad(c["hostname"])] = c["ip"]
        for ip in [c["ip"]] + list(c["diger_ipler"]):
            ip_idx[ip] = c["ip"]

    def uyumlu(x, y):
        return port_bilinmiyor(x) or port_bilinmiyor(y) or port_anahtar(x) == port_anahtar(y)

    detay_idx = {c["ip"]: {port_anahtar(d["ad"]): d for d in c.get("arayuz_detay", [])} for c in cihazlar}

    def det(dugum, port):
        """Düğümün (envanterdeyse) bu portundaki hız/ortam bilgisi; yoksa None."""
        return None if port_bilinmiyor(port) else detay_idx.get(dugum, {}).get(port_anahtar(port))

    kenarlar = []
    komsu_ip_hedef = {}      # komşu raporlarında görülen IP -> düğüm
    for c in cihazlar:
        for k in c["komsular"]:
            hedef = ip_idx.get(k["komsu_ip"]) or ad_idx.get(kisa_ad(k["komsu"]))
            if not hedef:
                hedef = "?" + (kisa_ad(k["komsu"]) or k["komsu_ip"])
                dugumler.setdefault(hedef, {
                    "id": hedef, "label": k["komsu"], "ip": k["komsu_ip"],
                    "model": k["platform"], "seri": "", "tip": "Envanterde yok",
                    "envanter": False})
            if k["komsu_ip"]:
                komsu_ip_hedef.setdefault(k["komsu_ip"], hedef)
            if hedef == c["ip"]:
                continue
            kaynak, lp, rp = c["ip"], k["yerel_port"], k["uzak_port"]
            for e in kenarlar:
                if e["a"] == kaynak and e["b"] == hedef:
                    pa, pb = lp, rp
                elif e["a"] == hedef and e["b"] == kaynak:
                    pa, pb = rp, lp
                else:
                    continue
                if uyumlu(e["pa"], pa) and uyumlu(e["pb"], pb):
                    if port_bilinmiyor(e["pa"]):
                        e["pa"] = pa
                    if port_bilinmiyor(e["pb"]):
                        e["pb"] = pb
                    e["p"] = "+".join(sorted(set(e["p"].split("+")) | set(k["protokol"].split("+"))))
                    e["da"] = e.get("da") or det(e["a"], e["pa"])
                    e["db"] = e.get("db") or det(e["b"], e["pb"])
                    break
            else:
                kenarlar.append({"a": kaynak, "b": hedef, "pa": lp, "pb": rp, "p": k["protokol"],
                                 "da": det(kaynak, lp), "db": det(hedef, rp)})

    # Erişilemeyen cihazlar (Excel'deki "Başarısız" sayfası)
    for ip, neden in basarisizlar:
        if ip in ip_idx:
            continue                                   # zaten envanterdeki bir cihazın IP'si
        hedef = komsu_ip_hedef.get(ip)
        if hedef and dugumler[hedef]["envanter"]:
            continue                                   # envanterdeki bir cihazın başka IP'si
        if hedef:                                      # komşu olarak görünen düğüm -> kırmızıya çevir
            dugumler[hedef].update({"tip": "Erişilemedi", "hata": neden, "ip": ip})
        else:                                          # hiçbir cihazın komşusu olarak görünmüyor
            dugumler["!" + ip] = {"id": "!" + ip, "label": ip, "ip": ip, "model": "", "seri": "",
                                  "tip": "Erişilemedi", "envanter": False, "hata": neden}

    gruplar = {}
    for e in kenarlar:
        a, b = sorted((e["a"], e["b"]))
        g = gruplar.setdefault((a, b), {"a": a, "b": b, "portlar": []})
        pa, pb = (e["pa"], e["pb"]) if e["a"] == a else (e["pb"], e["pa"])
        uclar = [d for d in (e.get("da"), e.get("db")) if d]
        hizlar = [d["hiz"] for d in uclar if d["hiz"]]
        ortamlar = {d["ortam"] for d in uclar if d["ortam"]}
        g["portlar"].append({
            "pa": pa, "pb": pb, "p": e["p"],
            "hiz": min(hizlar) if hizlar else 0,                     # iki uç farklı bildirirse düşük olan (gerçek hız)
            "ortam": "" if not ortamlar else (next(iter(ortamlar)) if len(ortamlar) == 1 else "karisik"),
        })

    return {"nodes": list(dugumler.values()), "links": list(gruplar.values())}


def topoloji_yaz(dosya, cihazlar, baslik="", basarisizlar=()):
    graf = topoloji_olustur(cihazlar, basarisizlar)
    for g in graf["links"]:                       # haritada kısaltılmış arayüz adları (Te1/0/1, Gi0/24 ...)
        for pr in g["portlar"]:
            pr["pa"], pr["pb"] = port_kisalt(pr["pa"]), port_kisalt(pr["pb"])
    veri = json.dumps(graf, ensure_ascii=False).replace("</", "<\\/")
    ek = " - " + html.escape(baslik) if baslik else ""
    with open(dosya, "w", encoding="utf-8") as f:
        f.write(TOPOLOJI_SABLONU.replace("__SURUM__", PROGRAM_SURUMU).replace("__VERI__", veri).replace("__BASLIK__", ek))
    return len(graf["nodes"]), len(graf["links"])


TOPOLOJI_SABLONU = r"""<!DOCTYPE html>
<html lang="tr"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="generator" content="Network Envanter v__SURUM__">
<title>Ağ Topolojisi__BASLIK__</title>
<style>
:root{--bg:#f6f7f9;--fg:#1d2733;--panel:#fff;--bd:#d5dae1;--acc:#d98e04;color-scheme:light}
@media(prefers-color-scheme:dark){:root{--bg:#161b22;--fg:#e6edf3;--panel:#1f2630;--bd:#3a4452;--acc:#f0b429;color-scheme:dark}}
html,body{margin:0;height:100%;background:var(--bg);color:var(--fg);font:13px Arial,sans-serif}
#bar{position:fixed;top:0;left:0;right:0;display:flex;flex-wrap:wrap;gap:10px;align-items:center;padding:8px 12px;background:var(--panel);border-bottom:1px solid var(--bd);z-index:10}
#q,select{padding:5px 8px;border:1px solid var(--bd);border-radius:6px;background:var(--bg);color:var(--fg)}
#q{width:210px}
#qc{opacity:.75}
button{padding:5px 10px;border:1px solid var(--bd);border-radius:6px;background:var(--bg);color:var(--fg);cursor:pointer}
#q:focus-visible,select:focus-visible,button:focus-visible,input:focus-visible,#lg .lg:focus-visible{outline:2px solid var(--acc);outline-offset:1px}
.lg{display:inline-flex;align-items:center;gap:4px;margin-right:8px}.lg i{width:11px;height:11px;border-radius:50%;display:inline-block}
#lg .lg{cursor:pointer;user-select:none}#lg .lg.kapali{opacity:.45;text-decoration:line-through}
#svg{position:fixed;inset:0;width:100%;height:100%;z-index:0;cursor:grab;touch-action:none;user-select:none}
#svg.tut{cursor:grabbing}
#bar svg{position:static;width:26px;height:8px;cursor:default;pointer-events:none}
#info{position:fixed;right:12px;top:56px;width:310px;max-height:calc(100% - 120px);overflow:auto;background:var(--panel);border:1px solid var(--bd);border-radius:8px;padding:10px 12px;display:none;z-index:5}
#info table{border-collapse:collapse;width:100%}#info td,#info th{padding:2px 4px;border-bottom:1px solid var(--bd);text-align:left;font-size:12px}
#info a{color:inherit;text-decoration:none}
</style></head><body>
<div id="bar"><b>Ağ Topolojisi__BASLIK__</b>
<input id="q" type="search" placeholder="Hostname / IP / seri / model ara" aria-label="Cihaz ara" title="Enter: sonraki eşleşmeye git · Shift+Enter: önceki · Esc: temizle"><span id="qc"></span>
<label><input id="pp" type="checkbox"> Port adları</label>
<label><input id="uu" type="checkbox" checked> Envanterde olmayan komşular</label>
<label><input id="hh" type="checkbox" checked> Erişilemeyen cihazlar</label>
<select id="dz" aria-label="Yerleşim düzeni" title="Yerleşim düzeni"><option value="kuvvet">Düzen: Serbest</option><option value="hiyer">Düzen: Hiyerarşik</option></select>
<button id="b1" title="Seçili düzende yerleşimi sıfırlar (kaydedilmiş konumlar silinir)">Yeniden düzenle</button><button id="b2">Sığdır</button><button id="b3">SVG indir</button>
<label><input id="hz" type="checkbox" checked> Hıza göre renklendir</label>
<span id="lg"></span><span id="lg2"></span><span id="cnt"></span></div>
<div id="info"></div>
<svg id="svg" xmlns="http://www.w3.org/2000/svg"><g id="vp"><g id="gE"></g><g id="gN"></g><g id="gL"></g></g></svg>
<script>
const DATA=__VERI__;
const VR={"Cisco IOS / IOS-XE":"#1f77b4","Cisco NX-OS":"#0b4f8a","Arista EOS":"#f28e2b","Extreme EXOS":"#8e5bd1","Juniper Junos":"#17a589","Huawei VRP":"#c2185b","Envanterde yok":"#9aa4b2","Erişilemedi":"#d62728"};
const dark=matchMedia("(prefers-color-scheme: dark)").matches,TXT=dark?"#e6edf3":"#1d2733",EDGE=dark?"#7d8a9b":"#8793a3",ACC=dark?"#f0b429":"#d98e04",BG=dark?"#161b22":"#f6f7f9";
const NS="http://www.w3.org/2000/svg",W=1600,H=1000;
const $=id=>document.getElementById(id);
const esc=s=>String(s==null?"":s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const nodes=DATA.nodes,byId={};nodes.forEach(n=>{byId[n.id]=n;n.deg=0});
const links=DATA.links.map(l=>Object.assign({},l,{s:byId[l.a],t:byId[l.b]}));
links.forEach(l=>{l.s.deg++;l.t.deg++});
const svg=$("svg"),vp=$("vp");
const mk=(tag,at,par)=>{const e=document.createElementNS(NS,tag);for(const k in at)e.setAttribute(k,at[k]);par.appendChild(e);return e};
const tip=(e,t)=>{mk("title",{},e).textContent=t};
const TS={"font-size":10,fill:TXT,"text-anchor":"middle","font-family":"Arial",stroke:BG,"stroke-width":3,"paint-order":"stroke","stroke-linejoin":"round"};
const HIZ=[[100000,"#ff7f0e"],[40000,"#e377c2"],[25000,"#9467bd"],[10000,"#1f77b4"],[2500,"#17becf"],[1000,"#2ca02c"],[100,"#bcbd22"],[10,"#9e9e9e"]];
const hizRenk=m=>{for(const [e,r] of HIZ)if(m>=e)return r;return EDGE};
const hizYaz=m=>m>=1000?(m/1000)+"G":m+"M";
const ortamYaz=o=>({bakir:"Bakır",fiber:"Fiber",karisik:"Bakır/Fiber"}[o]||"");
const hizOrtam=p=>{const t=[p.hiz?hizYaz(p.hiz):"",ortamYaz(p.ortam)].filter(Boolean).join(" · ");return t?" · "+t:""};
const DASH={fiber:"8 5",karisik:"2 5"};
links.forEach(l=>{
 const m=l.portlar.length>1;
 l.hiz=Math.max(0,...l.portlar.map(p=>p.hiz||0));
 const om=[...new Set(l.portlar.map(p=>p.ortam).filter(Boolean))];l.ortam=om.length>1?"karisik":(om[0]||"");
 l.renk=hizRenk(l.hiz);
 l.el=mk("line",{stroke:EDGE,"stroke-width":Math.max(2,Math.min(l.portlar.length*1.5,6)),"stroke-linecap":"round"},$("gE"));
 tip(l.el,l.s.label+" ⇄ "+l.t.label+"\n"+l.portlar.map(p=>p.pa+" ⇄ "+p.pb+hizOrtam(p)+(p.p?" ["+p.p+"]":"")).join("\n"));
 l.ta=mk("text",TS,$("gL"));l.tb=mk("text",TS,$("gL"));l.tm=mk("text",Object.assign({},TS,{"font-weight":"bold","font-size":11}),$("gL"));
 l.ta.textContent=m?"":l.portlar[0].pa;l.tb.textContent=m?"":l.portlar[0].pb;l.tm.textContent=m?"×"+l.portlar.length:"";
});
nodes.forEach(n=>{
 n.r=9+Math.min(14,n.deg*1.6);
 n.sk=n.hata?"#7f1d1d":(n.envanter?TXT:EDGE);
 n.g=mk("g",{"data-id":n.id,style:"cursor:pointer"},$("gN"));
 n.c=mk("circle",{r:n.r,fill:VR[n.tip]||"#2ca02c",stroke:n.sk,"stroke-width":1.4,"stroke-dasharray":(n.envanter||n.hata)?"":"3 2"},n.g);
 const ne=(n.eksik||[]).length;
 if(ne)mk("circle",{cx:n.r*.72,cy:-n.r*.72,r:4.5,fill:ACC,stroke:TXT,"stroke-width":.8},n.g);
 const t=mk("text",{y:n.r+12,"text-anchor":"middle","font-size":11,fill:TXT,"font-family":"Arial"},n.g);t.textContent=n.label;
 tip(n.g,[n.label,n.ip,n.model,n.seri,n.surum?"Yazılım: "+n.surum:"",n.uptime?"Uptime: "+n.uptime:"",n.tip,n.hata?"Erişilemedi: "+n.hata:"",ne?"Eksik veri: "+ne+" komut":""].filter(Boolean).join("\n"));
});
const gizli=new Set();     // legend'den kapatılan cihaz türleri
$("lg").innerHTML=[...new Set(nodes.map(n=>n.tip))].map(t=>`<span class="lg" tabindex="0" role="button" data-tip="${esc(t)}" title="Göster / gizle"><i style="background:${VR[t]||"#2ca02c"}"></i>${esc(t)}</span>`).join("");
{const hv=[...new Set(links.map(l=>l.hiz))].sort((a,b)=>b-a),ov=[...new Set(links.map(l=>l.ortam))].filter(Boolean);
 $("lg2").innerHTML=(links.length?'<span class="lg" style="margin-left:10px">Bağlantı:</span>':"")
  +hv.map(h=>`<span class="lg"><i style="background:${h?hizRenk(h):EDGE}"></i>${h?hizYaz(h):"hız ?"}</span>`).join("")
  +ov.map(o=>`<span class="lg"><svg width="26" height="8"><line x1="0" y1="4" x2="26" y2="4" stroke="currentColor" stroke-width="2"${DASH[o]?' stroke-dasharray="'+DASH[o]+'"':""}/></svg>${ortamYaz(o)}</span>`).join("")}
{const eh=nodes.filter(n=>(n.eksik||[]).length).length;
 $("cnt").textContent=nodes.filter(n=>n.envanter).length+" cihaz · "+links.reduce((s,l)=>s+l.portlar.length,0)+" bağlantı"+(nodes.some(n=>n.hata)?" · "+nodes.filter(n=>n.hata).length+" erişilemeyen":"")+(eh?" · "+eh+" cihazda eksik veri":"")}

// ---- durum --------------------------------------------------------------
let sel=null,mode="kuvvet",kokId=null,tohum=1,isoPos={x:W/2,y:H};
function mulberry32(a){return function(){a|=0;a=a+0x6D2B79F5|0;let t=Math.imul(a^a>>>15,1|a);t=t+Math.imul(t^t>>>7,61|t)^t;return((t^t>>>14)>>>0)/4294967296}}
let rnd=mulberry32(tohum);       // sabit tohum: aynı veri her açılışta aynı yerleşimi verir
const KEY="ag-topoloji:"+document.title;
const kayitOku=()=>{try{return JSON.parse(localStorage.getItem(KEY))||{}}catch(e){return{}}};
function kaydet(){try{const k=kayitOku(),p={};k.mod=mode;k.kok=kokId;nodes.forEach(n=>{p[n.id]=[Math.round(n.x),Math.round(n.y)]});k[mode]=p;localStorage.setItem(KEY,JSON.stringify(k))}catch(e){}}
let SH=true,SU=true;
const bayrak=()=>{SH=$("hh").checked;SU=$("uu").checked};
const vis=n=>!gizli.has(n.tip)&&(n.envanter||(n.hata?SH:SU));
const sorgu=()=>$("q").value.trim().toLowerCase();
const hit=(n,q)=>!q||[n.label,n.ip,n.model,n.seri,n.surum,n.tip].join(" ").toLowerCase().includes(q);

// ---- yerleşim -----------------------------------------------------------
const isoLbl=mk("text",Object.assign({},TS,{"font-size":12,"font-weight":"bold"}),$("gL"));
isoLbl.textContent="Bağlantısı bilinmeyen / erişilemeyen cihazlar";
function izole(net){   // bağlantısı olmayan düğümler: ana şemanın altında düzenli bir ızgarada
 const iso=nodes.filter(d=>d.deg===0);
 const xs=net.map(d=>d.x),ys=net.map(d=>d.y);
 const cx=net.length?(Math.min(...xs)+Math.max(...xs))/2:W/2,y0=net.length?Math.max(...ys)+150:H/2;
 const cols=Math.max(1,Math.min(12,Math.ceil(Math.sqrt(iso.length*2))));
 iso.forEach((d,i)=>{if(!d.fixed){d.x=cx+(i%cols-(cols-1)/2)*95;d.y=y0+Math.floor(i/cols)*85}});
 isoPos={x:cx,y:y0-50};
}
function layout(){   // serbest (kuvvet yönelimli) düzen
 const net=nodes.filter(d=>d.deg>0);
 const n=net.length,k=Math.sqrt(W*H/Math.max(n,1))*.8;let t=W/6;
 const iter=Math.max(60,Math.min(300,Math.round(1.2e8/(n*n/2+1))));   // büyük ağlarda sayfayı kilitlemesin
 net.forEach(d=>{if(!d.fixed){d.x=W/2+(rnd()-.5)*W*.7;d.y=H/2+(rnd()-.5)*H*.7}});
 for(let it=0;it<iter;it++){
  net.forEach(d=>{d.dx=0;d.dy=0});
  for(let i=0;i<n;i++)for(let j=i+1;j<n;j++){const a=net[i],b=net[j],dx=a.x-b.x,dy=a.y-b.y,d=Math.hypot(dx,dy)||.01,f=k*k/d/d;a.dx+=dx*f;a.dy+=dy*f;b.dx-=dx*f;b.dy-=dy*f}
  links.forEach(l=>{const a=l.s,b=l.t,dx=a.x-b.x,dy=a.y-b.y,f=(Math.hypot(dx,dy)||.01)/k;a.dx-=dx*f;a.dy-=dy*f;b.dx+=dx*f;b.dy+=dy*f});
  net.forEach(d=>{if(d.fixed)return;d.dx-=(d.x-W/2)*.02;d.dy-=(d.y-H/2)*.02;const m=Math.hypot(d.dx,d.dy)||.01,s=Math.min(m,t)/m;d.x+=d.dx*s;d.y+=d.dy*s});
  t*=Math.pow(.985,300/iter);
 }
 izole(net);
}
function layoutHiyer(){   // katmanlı düzen: kök(ler) üstte, her katman bir önceki katmana bağlı
 const net=nodes.filter(d=>d.deg>0);
 const adj=new Map(net.map(d=>[d,new Set()]));
 links.forEach(l=>{adj.get(l.s).add(l.t);adj.get(l.t).add(l.s)});
 const dg=d=>adj.get(d).size,ad=(a,b)=>String(a.label).localeCompare(String(b.label));
 // 1) birbirine bağlı cihaz grupları (bileşenler)
 const gez=new Set(),bil=[];
 net.forEach(s=>{if(gez.has(s))return;const k=[s];gez.add(s);
  for(let i=0;i<k.length;i++)adj.get(k[i]).forEach(o=>{if(!gez.has(o)){gez.add(o);k.push(o)}});
  bil.push({dugumler:k})});
 // 2) kök seçimi: en çok bağlantısı olan değil, ağın MERKEZİNDEKİ cihaz (diğer tüm cihazlara en yakın olan).
 //    Çekirdek genelde birkaç dağıtım switch'ine bağlanır; en çok bağlantı dağıtım katmanındadır.
 const kokSec=bn=>{
  const kk=kokId&&byId[kokId];if(kk&&bn.includes(kk))return[kk];
  let adaylar=bn.filter(d=>d.envanter);if(!adaylar.length)return[bn[0]];
  if(adaylar.length>1500)adaylar=adaylar.sort((a,b)=>dg(b)-dg(a)).slice(0,300);
  const o=adaylar.map(d=>{const m=new Map([[d,0]]),q=[d];let top=0,mx=0;
   for(let i=0;i<q.length;i++){const u=q[i],du=m.get(u);adj.get(u).forEach(v=>{if(!m.has(v)){m.set(v,du+1);q.push(v);top+=du+1;if(du+1>mx)mx=du+1}})}
   return{d,mx,top}}).sort((a,b)=>(a.mx-b.mx)||(a.top-b.top)||(dg(b.d)-dg(a.d))||ad(a.d,b.d));
  return o.filter(x=>x.mx===o[0].mx&&x.top<=o[0].top*1.15).slice(0,3).map(x=>x.d);   // ikili çekirdek: en fazla 3 kök
 };
 // 3) kök(ler)den başlayarak katman numarası ver
 bil.forEach(b=>{
  const koklar=kokSec(b.dugumler),sev=new Map(koklar.map(d=>[d,0])),q=[...koklar];
  for(let i=0;i<q.length;i++){const d=q[i];adj.get(d).forEach(o=>{if(!sev.has(o)){sev.set(o,sev.get(d)+1);q.push(o)}})}
  b.sev=sev;b.dugumler=q;
 });
 bil.sort((a,b)=>b.dugumler.length-a.dugumler.length);
 const GX=120,GY=150,SAT=80,MAXC=16;let xOff=0;
 bil.forEach(b=>{
  const lv=[];b.dugumler.forEach(d=>{const s=b.sev.get(d);(lv[s]=lv[s]||[]).push(d)});
  lv.forEach(a=>a.sort(ad));
  const pos=new Map(),yaz=a=>a.forEach((d,i)=>pos.set(d,a.length>1?i/(a.length-1):.5));
  lv.forEach(yaz);
  const sirala=(i,ref)=>{const a=lv[i],bc=new Map(a.map(d=>{const v=[...adj.get(d)].filter(o=>b.sev.get(o)===ref).map(o=>pos.get(o));return[d,v.length?v.reduce((s,x)=>s+x,0)/v.length:null]}));
   a.sort((x,y)=>{const bx=bc.get(x),by=bc.get(y);if(bx==null&&by==null)return ad(x,y);if(bx==null)return 1;if(by==null)return -1;return bx-by||ad(x,y)});yaz(a)};
  for(let r=0;r<4;r++){for(let i=1;i<lv.length;i++)sirala(i,i-1);for(let i=lv.length-2;i>=0;i--)sirala(i,i+1)}
  let y=0,genis=0;const yer=[];
  lv.forEach(a=>{
   const sat=Math.ceil(a.length/MAXC),per=Math.ceil(a.length/sat);
   a.forEach((d,j)=>{const r=Math.floor(j/per),c=j%per;yer.push([d,(c-(per-1)/2)*GX+((sat>1&&r%2)?GX/2:0),y+r*SAT])});
   genis=Math.max(genis,per*GX+(sat>1?GX/2:0));y+=(sat-1)*SAT+GY;
  });
  const cx=xOff+genis/2;
  yer.forEach(([d,x,yy])=>{if(!d.fixed){d.x=cx+x;d.y=100+yy}});
  xOff+=genis+GX*1.5;
 });
 izole(net);
}
function yerlestir(yeni){   // yeni=true: kayıtlı konumları yok say, sıfırdan düzenle
 if(yeni)rnd=mulberry32(++tohum);
 const kay=yeni?{}:(kayitOku()[mode]||{});
 nodes.forEach(n=>{n.fixed=0;const p=kay[n.id];if(Array.isArray(p)&&isFinite(p[0])&&isFinite(p[1])){n.x=+p[0];n.y=+p[1];n.fixed=1}});
 if(nodes.every(n=>n.fixed))izole(nodes.filter(d=>d.deg>0));   // tüm konumlar kayıtlı: yeniden hesaplamaya gerek yok
 else(mode==="hiyer"?layoutHiyer:layout)();
 kaydet();
}

// ---- çizim --------------------------------------------------------------
function kademele(){   // bir cihazdan çıkan yakın açılı bağlantıların port adlarını farklı uzaklıklara yerleştirir
 const by=new Map();
 links.forEach(l=>{l.ka=l.kb=0;
  if(l.portlar.length>1||!vis(l.s)||!vis(l.t)||(sel&&l.s!==sel&&l.t!==sel))return;
  [[l.s,l.t,"ka"],[l.t,l.s,"kb"]].forEach(([n,o,k])=>{if(!by.has(n))by.set(n,[]);by.get(n).push({l,k,ang:Math.atan2(o.y-n.y,o.x-n.x)})})});
 by.forEach(arr=>{if(arr.length<2)return;arr.sort((x,y)=>x.ang-y.ang);let lv=0;
  arr.forEach((x,i)=>{lv=(i&&x.ang-arr[i-1].ang<.45)?(lv+1)%3:0;x.l[x.k]=lv})});
}
function draw(){
 bayrak();
 const q=sorgu(),sp=$("pp").checked,m=q?nodes.filter(n=>vis(n)&&hit(n,q)):[];
 if(sel||sp)kademele();
 $("qc").textContent=q?m.length+" eşleşme":"";
 const nb=new Set();if(sel)links.forEach(l=>{if(l.s===sel)nb.add(l.t);else if(l.t===sel)nb.add(l.s)});
 const ok=n=>hit(n,q)&&(!sel||n===sel||nb.has(n));
 const place=(e,x,y,s)=>{e.setAttribute("x",x);e.setAttribute("y",y-3);e.style.display=s?"":"none"};
 nodes.forEach(n=>{n.g.setAttribute("transform","translate("+n.x+","+n.y+")");n.g.style.display=vis(n)?"":"none";n.g.style.opacity=ok(n)?1:.15;
  n.c.setAttribute("stroke",n===sel?ACC:n.sk);n.c.setAttribute("stroke-width",n===sel?3.5:1.4)});
 isoLbl.setAttribute("x",isoPos.x);isoLbl.setAttribute("y",isoPos.y);
 isoLbl.style.display=nodes.some(n=>n.deg===0&&vis(n))?"":"none";
 links.forEach(l=>{
  const a=l.s,b=l.t,v=vis(a)&&vis(b),dx=b.x-a.x,dy=b.y-a.y,d=Math.hypot(dx,dy)||1,ex=dx/d,ey=dy/d,mc=l.portlar.length>1,mine=!!sel&&(a===sel||b===sel);
  l.el.setAttribute("x1",a.x);l.el.setAttribute("y1",a.y);l.el.setAttribute("x2",b.x);l.el.setAttribute("y2",b.y);
  l.el.style.display=v?"":"none";l.el.style.opacity=((!q||hit(a,q)||hit(b,q))&&(!sel||mine))?.9:.12;
  l.el.setAttribute("stroke",$("hz").checked?l.renk:EDGE);l.el.setAttribute("stroke-dasharray",DASH[l.ortam]||"");
  const pg=sel?mine:sp;   // bir cihaz seçiliyse yalnızca onun port adları gösterilir (etiket kalabalığı olmaz)
  const da=a.r+26+16*(l.ka||0),db=b.r+26+16*(l.kb||0);
  place(l.ta,a.x+ex*da,a.y+ey*da,v&&pg&&!mc);
  place(l.tb,b.x-ex*db,b.y-ey*db,v&&pg&&!mc);
  place(l.tm,(a.x+b.x)/2,(a.y+b.y)/2,v&&mc&&(!sel||mine));
 });
}
let tx=0,ty=0,sc=1;const apply=()=>vp.setAttribute("transform","translate("+tx+","+ty+") scale("+sc+")");
function fit(){
 bayrak();const v=nodes.filter(vis);if(!v.length)return;
 const xs=v.map(n=>n.x),ys=v.map(n=>n.y),x0=Math.min(...xs),x1=Math.max(...xs),y0=Math.min(...ys),y1=Math.max(...ys);
 const bh=$("bar").offsetHeight||50,vw=innerWidth,vh=innerHeight-bh;sc=Math.min(vw/(x1-x0+160),vh/(y1-y0+160),2);
 tx=(vw-(x0+x1)*sc)/2;ty=bh+(vh-(y0+y1)*sc)/2;apply();
}
function odakla(n){   // cihazı seç, yakınlaştır ve (sağdaki panel payı bırakarak) ortala
 show(n);const bh=$("bar").offsetHeight||50;
 sc=Math.min(3,Math.max(sc,1.2));tx=(innerWidth-330)/2-n.x*sc;ty=bh+(innerHeight-bh)/2-n.y*sc;apply();
}
function kapat(){$("info").style.display="none";if(sel){sel=null;draw()}}
function show(n){
 sel=n;
 const rows=[];links.forEach(l=>{const bs=l.s===n;if(!bs&&l.t!==n)return;const o=bs?l.t:l.s;
  l.portlar.forEach(p=>rows.push("<tr><td>"+esc(bs?p.pa:p.pb)+"</td><td>→ "+esc(o.label)+"</td><td>"+esc(bs?p.pb:p.pa)+"</td><td>"+esc(p.p)+"</td><td>"+esc(hizOrtam(p).replace(" · ",""))+"</td></tr>"))});
 const ne=n.eksik||[],i=$("info");i.style.display="block";i.style.top=(($("bar").offsetHeight||50)+8)+"px";
 i.innerHTML='<a href="#" id="x" style="float:right" aria-label="Kapat">✕</a><b style="font-size:14px">'+esc(n.label)+"</b><div>"+esc(n.tip)+"</div>"+(n.hata?'<div style="color:#d62728">Erişilemedi: '+esc(n.hata)+"</div>":"")+"<div>IP: "+(esc(n.ip)||"-")+"</div><div>Model: "+(esc(n.model)||"-")+"</div><div>Seri: "+(esc(n.seri)||"-")+"</div>"
  +(n.envanter?"<div>Yazılım: "+(esc(n.surum)||"-")+"</div><div>Uptime: "+(esc(n.uptime)||"-")+"</div>":"")
  +(ne.length?'<div style="margin-top:6px"><b>Eksik veri ('+ne.length+")</b><br>"+ne.map(esc).join("<br>")+"</div>":"")
  +(n.deg?'<p><button id="kok">'+(kokId===n.id?"Otomatik kök seçimine dön":"Hiyerarşide kök yap")+"</button></p>":"")
  +"<p><b>Bağlantılar ("+rows.length+')</b></p><table><tr><th>Yerel</th><th>Komşu</th><th>Uzak</th><th></th><th>Hız / Ortam</th></tr>'+rows.join("")+"</table>";
 $("x").onclick=e=>{e.preventDefault();kapat()};
 const kb=$("kok");if(kb)kb.onclick=()=>{kokId=(kokId===n.id)?null:n.id;mode="hiyer";$("dz").value=mode;yerlestir(true);draw();fit();show(n)};
 draw();
}

// ---- fare / dokunma -----------------------------------------------------
let drag=null,pan=null;
const TUT=4,birak=()=>{if(drag&&drag.moved)kaydet();drag=pan=null;svg.classList.remove("tut")};
svg.addEventListener("pointerdown",e=>{if(e.button!==0)return;
 const g=e.target.closest("[data-id]");
 if(g){drag=byId[g.dataset.id];drag.moved=0;drag.sx=e.clientX;drag.sy=e.clientY;drag.ox=drag.x-(e.clientX-tx)/sc;drag.oy=drag.y-(e.clientY-ty)/sc}
 else pan={x:e.clientX-tx,y:e.clientY-ty,sx:e.clientX,sy:e.clientY,moved:0};
 svg.classList.add("tut");
 try{svg.setPointerCapture(e.pointerId)}catch(_){}});
svg.addEventListener("pointermove",e=>{
 const o=drag||pan;if(!o)return;
 if(!o.moved&&Math.hypot(e.clientX-o.sx,e.clientY-o.sy)<TUT)return;   // küçük titremeler tıklama sayılır
 o.moved=1;
 if(drag){drag.fixed=1;drag.x=(e.clientX-tx)/sc+drag.ox;drag.y=(e.clientY-ty)/sc+drag.oy;draw()}
 else{tx=e.clientX-pan.x;ty=e.clientY-pan.y;apply()}});
svg.addEventListener("pointerup",e=>{if(e.button!==0)return;
 try{if(drag&&!drag.moved)show(drag);else if(pan&&!pan.moved)kapat()}finally{birak()}});
svg.addEventListener("pointercancel",birak);svg.addEventListener("lostpointercapture",birak);
svg.addEventListener("wheel",e=>{e.preventDefault();const ns=Math.min(5,Math.max(.1,sc*(e.deltaY<0?1.15:1/1.15)));
 tx=e.clientX-(e.clientX-tx)*ns/sc;ty=e.clientY-(e.clientY-ty)*ns/sc;sc=ns;apply()},{passive:false});

// ---- araç çubuğu --------------------------------------------------------
let eslNo=-1;
$("q").oninput=()=>{eslNo=-1;draw()};
$("q").onkeydown=e=>{
 if(e.key==="Enter"){e.preventDefault();bayrak();const q=sorgu(),m=q?nodes.filter(n=>vis(n)&&hit(n,q)):[];if(!m.length)return;
  eslNo=eslNo<0?(e.shiftKey?m.length-1:0):(eslNo+(e.shiftKey?-1:1)+m.length)%m.length;odakla(m[eslNo])}
 else if(e.key==="Escape"){$("q").value="";eslNo=-1;draw()}};
$("hz").onchange=draw;$("pp").onchange=draw;$("uu").onchange=()=>{draw();fit()};$("hh").onchange=()=>{draw();fit()};
$("dz").onchange=()=>{mode=$("dz").value;yerlestir(false);draw();fit()};
$("b1").onclick=()=>{yerlestir(true);draw();fit()};
$("b2").onclick=fit;
$("b3").onclick=()=>{const c=svg.cloneNode(true),r=document.createElementNS(NS,"rect");
 c.setAttribute("width",innerWidth);c.setAttribute("height",innerHeight);r.setAttribute("width","100%");r.setAttribute("height","100%");
 r.setAttribute("fill",BG);c.insertBefore(r,c.firstChild);
 const a=document.createElement("a");a.href=URL.createObjectURL(new Blob([new XMLSerializer().serializeToString(c)],{type:"image/svg+xml"}));a.download="topoloji.svg";a.click()};
const lgTik=e=>{const s=e.target.closest("[data-tip]");if(!s)return;const t=s.dataset.tip;if(gizli.has(t))gizli.delete(t);else gizli.add(t);s.classList.toggle("kapali");draw();fit()};
$("lg").addEventListener("click",lgTik);
$("lg").addEventListener("keydown",e=>{if(e.key==="Enter"||e.key===" "){e.preventDefault();lgTik(e)}});
addEventListener("keydown",e=>{if(e.key==="Escape"&&document.activeElement!==$("q"))kapat()});

{const k0=kayitOku();if(k0.mod==="hiyer")mode="hiyer";if(k0.kok&&byId[k0.kok])kokId=k0.kok;$("dz").value=mode}
yerlestir(false);draw();fit();addEventListener("resize",fit);
</script></body></html>
"""

# ----------------------------------------------------------------------------
# TOPLAMA VE KOMŞU KEŞFİ
# ----------------------------------------------------------------------------
def cihazlari_topla(ipler, credentials, threads, kaynaklar, onek="", etiket=""):
    """
    ipler: bağlanılacak IP'ler. kaynaklar: {ip: 'Bulunma şekli'}.
    Dönüş: (basarili_cihazlar, [(ip, hata), ...])
    """
    ek = f"[{etiket}] " if etiket else ""
    basarili, basarisiz = [], []
    with ThreadPoolExecutor(max_workers=max(1, min(threads, len(ipler)))) as ex:
        isler = {ex.submit(cihaz_bilgisi_topla, ip, credentials): str(ip) for ip in ipler}
        for is_ in as_completed(isler):
            ip = isler[is_]
            bilgi, hata = is_.result()
            if bilgi:
                bilgi["kaynak"] = kaynaklar.get(ip, "")
                surum = f"  v{bilgi['surum']}" if bilgi.get("surum") else ""
                uyari = f"  [UYARI: {len(bilgi['eksik'])} komut çalışmadı]" if bilgi.get("eksik") else ""
                if bilgi["tip"] in DENEYSEL_TIPLER:
                    uyari += "  [DENEYSEL destek: sonuçları doğrulayın]"
                yaz(f"{ek}[OK]    {ip:<15} {bilgi['hostname']}  {bilgi['model']}{surum}  "
                    f"[{bilgi['tip']}]  ({len(bilgi['komsular'])} komşu){uyari}")
                basarili.append(bilgi)
            else:
                yaz(f"{ek}[HATA]  {ip:<15} {hata}")
                basarisiz.append((ip, onek + hata))
    return basarili, basarisiz


def kesif_yap(cihazlar, basarisizlar, denenen, credentials, threads, max_tur, etiket=""):
    """
    CDP/LLDP ile görülen ama henüz taranmamış komşu switch'lere (yalnızca özel IP
    aralıklarında) aynı credential'larla bağlanıp envantere ekler. Yeni komşu
    kalmayana veya max_tur'a ulaşılana kadar tekrarlar.
    cihazlar ve basarisizlar listeleri yerinde güncellenir.
    """
    ek = f"[{etiket}] " if etiket else ""
    taranan = denenen                          # set ya da AgKumesi (bellekte tutulmayan sorgu)
    denenen = {c["ip"] for c in cihazlar} | {ip for ip, _ in basarisizlar}
    for tur in range(1, max_tur + 1):
        bilinen_adlar = {kisa_ad(c["hostname"]) for c in cihazlar}
        adaylar = {}                                   # ip -> onu gören cihazın hostname'i
        for c in cihazlar:
            for k in c["komsular"]:
                ip = k["komsu_ip"]
                if not ip or ip in denenen or ip in taranan or kisa_ad(k["komsu"]) in bilinen_adlar:
                    continue
                try:
                    ozel = ipaddress.ip_address(ip).is_private
                except ValueError:
                    continue
                if ozel:                               # genel IP'lere asla bağlanma
                    adaylar.setdefault(ip, c["hostname"])
        if not adaylar:
            break

        denenen.update(adaylar)
        yaz(f"{ek}[KEŞİF] Tur {tur}: taranmamış {len(adaylar)} komşu bulundu, deneniyor...")
        ipler = list(adaylar)
        acik_kumesi = acik_portlari_tara(ipler)
        ssh_acik = [ip for ip in ipler if ip in acik_kumesi]
        for ip in ipler:
            if ip not in acik_kumesi:
                basarisizlar.append((ip, f"Komşu keşfi ({adaylar[ip]}): SSH portu kapalı, "
                                         f"yönetilemiyor olabilir"))
        kaynaklar = {ip: f"Komşu keşfi ({adaylar[ip]})" for ip in ssh_acik}
        yeni, hatali = cihazlari_topla(ssh_acik, credentials, threads, kaynaklar, "Komşu keşfi: ", etiket)
        cihazlar.extend(yeni)
        basarisizlar.extend(hatali)


# ----------------------------------------------------------------------------
# TARAMA GEÇMİŞİ VE TARAMALAR ARASI FARK
# ----------------------------------------------------------------------------
def gecmis_ozeti_olustur(cihazlar, basarisizlar, networkler):
    """Bu taramanın karşılaştırmaya yetecek özetini (JSON'a uygun) çıkarır."""
    graf = topoloji_olustur(cihazlar)
    adlar = {n["id"]: n["label"] for n in graf["nodes"]}
    linkler = [{"a": adlar[g["a"]], "pa": p["pa"], "b": adlar[g["b"]], "pb": p["pb"]}
               for g in graf["links"] for p in g["portlar"]]
    return {
        "networkler": sorted(str(n) for n in networkler),
        "cihazlar": [{"hostname": c["hostname"], "ip": c["ip"], "model": c["model"],
                      "seri": c["seri"], "tip": c["tip"], "diger_ipler": list(c["diger_ipler"]),
                      "surum": c.get("surum", ""), "acilis": c.get("acilis", "")}
                     for c in cihazlar],
        "linkler": linkler,
        "basarisiz_ipler": [ip for ip, _ in basarisizlar],
    }


def _gecmis_tablosu_hazirla(baglanti):
    baglanti.execute("CREATE TABLE IF NOT EXISTS taramalar ("
                     "id INTEGER PRIMARY KEY AUTOINCREMENT, zaman TEXT NOT NULL, veri TEXT NOT NULL, etiket TEXT)")
    kolonlar = [r[1] for r in baglanti.execute("PRAGMA table_info(taramalar)")]
    if "etiket" not in kolonlar:                       # etiket öncesi oluşturulmuş eski veritabanı
        baglanti.execute("ALTER TABLE taramalar ADD COLUMN etiket TEXT")


def onceki_taramayi_oku(db_yolu, etiket=""):
    """Aynı etiketli son taramayı verir. Dönüş: (zaman, ozet) - kayıt yoksa (None, None)."""
    if not os.path.exists(db_yolu):
        return None, None
    baglanti = sqlite3.connect(db_yolu, timeout=30)
    try:
        _gecmis_tablosu_hazirla(baglanti)
        satir = baglanti.execute(
            "SELECT zaman, veri FROM taramalar WHERE etiket = ? ORDER BY id DESC LIMIT 1",
            (etiket,)).fetchone()
        baglanti.commit()
    except sqlite3.OperationalError:
        satir = None
    finally:
        baglanti.close()
    return (satir[0], json.loads(satir[1])) if satir else (None, None)


def taramayi_kaydet(db_yolu, ozet, etiket=""):
    baglanti = sqlite3.connect(db_yolu, timeout=30)
    try:
        _gecmis_tablosu_hazirla(baglanti)
        baglanti.execute("INSERT INTO taramalar (zaman, veri, etiket) VALUES (?, ?, ?)",
                         (datetime.now().isoformat(timespec="seconds"),
                          json.dumps(ozet, ensure_ascii=False), etiket))
        baglanti.commit()
    finally:
        baglanti.close()


def cihaz_anahtari(c):
    """Cihazın kimliği: seri no (donanıma bağlı, değişmez); yoksa hostname."""
    return c["seri"] or kisa_ad(c["hostname"])


def link_anahtari(l):
    """Bağlantının yönden bağımsız kimliği: (cihaz, port) çifti."""
    uclar = [(kisa_ad(l["a"]), "" if port_bilinmiyor(l["pa"]) else port_anahtar(l["pa"])),
             (kisa_ad(l["b"]), "" if port_bilinmiyor(l["pb"]) else port_anahtar(l["pb"]))]
    return tuple(sorted(uclar))


def link_metni(l):
    return " ".join(f'{l["a"]} {port_kisalt(l["pa"])} <-> {l["b"]} {port_kisalt(l["pb"])}'.split())


def farklari_bul(onceki, simdiki):
    """İki tarama arasındaki farkları [tür, konu, önceki, şimdi, not] satırları olarak verir."""
    satirlar = []
    if set(onceki["networkler"]) != set(simdiki["networkler"]):
        satirlar.append(["Uyarı", "Network listesi değişti", ", ".join(onceki["networkler"]),
                         ", ".join(simdiki["networkler"]),
                         "Kapsam farkı nedeniyle 'Kayıp cihaz' kayıtları yanıltıcı olabilir."])

    eski = {cihaz_anahtari(c): c for c in onceki["cihazlar"]}
    yeni = {cihaz_anahtari(c): c for c in simdiki["cihazlar"]}

    # Aynı cihaz (aynı kimlik) - alanları değişmiş mi?
    for anahtar in sorted(eski.keys() & yeni.keys()):
        e, y = eski[anahtar], yeni[anahtar]
        if e["hostname"] != y["hostname"]:
            satirlar.append(["Hostname değişti", y["ip"], e["hostname"], y["hostname"], ""])
        if not ({e["ip"], *e["diger_ipler"]} & {y["ip"], *y["diger_ipler"]}):
            satirlar.append(["IP adresi değişti", y["hostname"], e["ip"], y["ip"], ""])
        if e["model"] != y["model"]:
            satirlar.append(["Model değişti", y["hostname"], e["model"], y["model"], ""])
        if e.get("surum") and y.get("surum") and e["surum"] != y["surum"]:
            satirlar.append(["Yazılım sürümü değişti", y["hostname"], e["surum"], y["surum"],
                             "Yükseltme veya düşürme yapılmış olabilir"])
        if e.get("acilis") and y.get("acilis"):
            try:
                fark = (datetime.fromisoformat(y["acilis"]) - datetime.fromisoformat(e["acilis"])).total_seconds()
            except ValueError:
                fark = 0
            if fark > 600:      # uptime dakika hassasiyetinde okunur; 10 dk altı ölçüm farkıdır
                satirlar.append(["Yeniden başlatıldı", y["hostname"], "Açılış: " + e["acilis"].replace("T", " "),
                                 "Açılış: " + y["acilis"].replace("T", " "),
                                 "Önceki taramadan sonra cihazın uptime'ı sıfırlanmış (reload, güç kesintisi veya yükseltme)"])

    eski_kalan = {k: v for k, v in eski.items() if k not in yeni}
    yeni_kalan = {k: v for k, v in yeni.items() if k not in eski}

    # Aynı hostname, farklı seri no -> donanım değişmiş olabilir
    for k, y in list(yeni_kalan.items()):
        eslesen = next((ek for ek, e in eski_kalan.items()
                        if kisa_ad(e["hostname"]) == kisa_ad(y["hostname"])), None)
        if eslesen:
            e = eski_kalan.pop(eslesen)
            del yeni_kalan[k]
            satirlar.append(["Seri no değişti", y["hostname"], e["seri"], y["seri"],
                             "Donanım değişimi (RMA) veya stack üyesi ekleme/çıkarma olabilir"])
            if e["model"] != y["model"]:
                satirlar.append(["Model değişti", y["hostname"], e["model"], y["model"], ""])

    for y in yeni_kalan.values():
        satirlar.append(["Yeni cihaz", y["hostname"], "", y["ip"], f'{y["model"]} / {y["tip"]}'])

    kapsam = [ipaddress.ip_network(n) for n in simdiki["networkler"]]
    basarisiz = set(simdiki["basarisiz_ipler"])
    for e in eski_kalan.values():
        if e["ip"] in basarisiz:
            neden = "Bu taramada SSH ile okunamadı (cihaz hâlâ ağda olabilir)"
        elif not any(ipaddress.ip_address(e["ip"]) in n for n in kapsam):
            neden = "IP'si bu taramanın kapsamı dışında"
        else:
            neden = "Yanıt vermedi - ağdan çıkmış veya kapalı olabilir"
        satirlar.append(["Kayıp cihaz", e["hostname"], e["ip"], "", neden])

    # Bağlantılar
    eski_l = {link_anahtari(l): l for l in onceki["linkler"]}
    yeni_l = {link_anahtari(l): l for l in simdiki["linkler"]}
    okunan = {kisa_ad(c["hostname"]) for c in simdiki["cihazlar"]}
    for a in sorted(yeni_l.keys() - eski_l.keys()):
        satirlar.append(["Yeni bağlantı", link_metni(yeni_l[a]), "", "Var", ""])
    for a in sorted(eski_l.keys() - yeni_l.keys()):
        l = eski_l[a]
        belirsiz = kisa_ad(l["a"]) not in okunan or kisa_ad(l["b"]) not in okunan
        satirlar.append(["Kopan bağlantı", link_metni(l), "Vardı", "",
                         "Uç cihazlardan biri bu taramada okunamadı; bağlantı kopmamış olabilir"
                         if belirsiz else ""])
    return satirlar


# ----------------------------------------------------------------------------
# ANA AKIŞ
# ----------------------------------------------------------------------------
def ham_cikti_yaz(kayit, ip, klasor, anonim):
    """(komut, çıktı) listesini dosyaya yazar: şifre benzeri değerler her zaman maskelenir; anonim=True ise IP, MAC,
    seri no ve cihaz adları da değiştirilir (dosya adında gerçek IP bulunmaz). Dönüş: dosya yolu."""
    os.makedirs(klasor, exist_ok=True)
    dosya = os.path.join(klasor, ("ham_cikti_anonim_" if anonim else f"ham_cikti_{ip}_") + f"{datetime.now():%Y%m%d_%H%M%S}.txt")
    maskeli = [(komut, maskele(cikti)) for komut, cikti in kayit]
    if anonim:
        degistir_fn = Anonimlestirici([c for _, c in maskeli])
        maskeli = [(komut, degistir_fn(cikti)) for komut, cikti in maskeli]
    with open(dosya, "w", encoding="utf-8") as f:
        for komut, cikti in maskeli:
            f.write("===== " + komut + " =====\n" + cikti + "\n\n")
    return dosya


OKUMA_KOMUTU_RE = re.compile(r"(?:show|display|get)[ \t]+[^;&\r\n]+", re.I)


def okuma_komutu_mu(komut):
    """--komut yalnızca okuma komutlarını (show / display / get) kabul eder; zincirleme (; &) ve çok satır reddedilir."""
    return bool(OKUMA_KOMUTU_RE.fullmatch(komut.strip()))


def numune_topla(ip, credentials, komutlar, surucu, klasor, anonim):
    """--cihaz IP --komut "..." : desteklenmeyen bir cihazdan çıktı örneği toplar (yeni üretici desteği için).
    Yalnızca okuma komutları çalıştırılır. Dönüş: çıkış kodu."""
    yanlis = [k for k in komutlar if not okuma_komutu_mu(k)]
    if yanlis:
        yaz("[HATA] Yalnızca okuma komutları kabul edilir (show / display / get ile başlamalı; ';' ve '&' kullanılamaz): "
            + "; ".join(yanlis))
        return 2
    yaz(f"[*] Örnek toplama: {ip}" + (f"  (sürücü: {surucu})" if surucu else "") + f"  ({len(komutlar)} komut)")
    baglanti, surucu_adi, hata = ssh_baglan(ip, credentials, zorla_surucu=surucu)
    if baglanti is None:
        yaz("[HATA] " + hata)
        if not surucu and "Desteklenmeyen" in hata:
            yaz("[*] Desteklenmeyen bir cihazdan örnek toplamak için Netmiko sürücüsünü verin, ör.:  --cihaz-tipi hp_procurve  "
                "(hp_procurve, fortinet, hp_comware, ...)")
        return 1
    kayit = []
    try:
        try:
            if not baglanti.check_enable_mode():
                baglanti.enable()
        except Exception:
            pass
        for komut in komutlar:
            try:
                kayit.append((komut, baglanti.send_command(komut, read_timeout=120)))
                yaz(f"[OK] {komut}")
            except Exception as e:
                kayit.append((komut, f"(HATA: {type(e).__name__}: {e})"))
                yaz(f"[HATA] {komut}: {type(e).__name__}")
    finally:
        try:
            baglanti.disconnect()
        except Exception:
            pass
    dosya = ham_cikti_yaz(kayit, ip, klasor, anonim)
    yaz("[*] Komut çıktıları: " + dosya)
    yaz("[!] Anonimleştirme en iyi çabayla yapılır: IP, MAC, seri no ve cihaz adları değiştirilir; port açıklamaları ve diğer "
        "serbest metinler değiştirilmez. Paylaşmadan önce dosyayı gözden geçirin." if anonim else
        "[*] Bu dosyayı paylaşacaksanız --anonim ile tekrar çalıştırın.")
    return 0


def tek_cihaz_dene(ip, credentials, klasor, anonim=False):
    """--cihaz IP: tek cihazı dener, sonucu yazar ve komut çıktılarını (şifre benzeri alanlar gizlenerek) kaydeder."""
    global HAM_KAYIT
    os.makedirs(klasor, exist_ok=True)
    HAM_KAYIT = []
    yaz("[*] Tek cihaz denemesi: " + ip)
    t0 = sayac()
    try:
        bilgi, hata = cihaz_bilgisi_topla(ip, credentials)
    finally:
        kayit, HAM_KAYIT = HAM_KAYIT, None
    dosya = ham_cikti_yaz(kayit, ip, klasor, anonim)
    yaz("[*] Süre: " + f"{sayac() - t0:.1f}" + " sn")
    if bilgi:
        yaz("[OK] " + bilgi["hostname"] + " | " + bilgi["model"] + " | seri: " + bilgi["seri"] + " | " + bilgi["tip"])
        yaz("     Komşu: " + str(len(bilgi["komsular"])) + " | RADIUS: " + str(len(bilgi.get("radius", [])))
            + " | TACACS+: " + str(len(bilgi.get("tacacs", []))) + " | Çoklu MAC'li port: "
            + str(len(bilgi.get("coklu_mac", []))))
        yaz("     Yazılım: " + (bilgi.get("surum") or "?") + " | Uptime: " + (bilgi.get("uptime") or "?"))
        if bilgi["tip"] in DENEYSEL_TIPLER:
            yaz(f"     [!] {bilgi['tip']} desteği DENEYSELDİR: çıktı biçimleri gerçek cihazla doğrulanmadı. Değerleri cihazdan "
                f"kontrol edin; yanlış/boş olanlar için --anonim ham çıktıyı paylaşın.")
        yaz("     Port: " + (f"{bilgi['port_kullanilan']} kullanılan / {bilgi['port_toplam']} toplam"
                             if bilgi.get("port_toplam") is not None else "?  (arayüz durumu okunamadı veya platform desteklenmiyor)"))
        for e in bilgi.get("eksik", []):
            yaz("     [EKSİK] " + e["komut"] + " -> " + e["neden"])
    else:
        yaz("[HATA] " + str(hata))
    yaz("[*] Komut çıktıları: " + dosya)
    if anonim:
        yaz("[!] Anonimleştirme en iyi çabayla yapılır: IP, MAC, seri no ve cihaz adları değiştirilir; port açıklamaları ve "
            "diğer serbest metinler değiştirilmez. Paylaşmadan önce dosyayı gözden geçirin.")
    else:
        yaz("[*] Bu dosyayı paylaşacaksanız --anonim ile tekrar çalıştırın (IP, MAC, seri no ve cihaz adları değiştirilir).")
    return 0 if bilgi else 1


def girdi_yolu(verilen, varsayilan_ad):
    """-n / -c verilmediyse: önce geçerli klasörde, yoksa programın (exe/script) klasöründe ara.
    (Zamanlanmış görevde geçerli klasör genellikle C:\\Windows\\System32 olur.)"""
    if verilen:
        return verilen
    if os.path.exists(varsayilan_ad):
        return varsayilan_ad
    return os.path.join(UYGULAMA_KLASORU, varsayilan_ad)


def kendi_kendini_kontrol():
    """
    --kontrol: Kurulum / exe paketlemesi sağlıklı mı? Hiçbir cihaza bağlanmadan denenir.
    Exe derlendikten sonra, kapalı ağa taşımadan önce çalıştırın. Çıkış kodu: 0 = sorun yok.
    """
    import platform
    import tempfile
    hatalar = []

    def adim(ad, fonksiyon):
        try:
            sonuc = fonksiyon()
            yaz("[TAMAM] " + ad + (": " + str(sonuc) if sonuc else ""))
        except Exception as e:
            hatalar.append(ad)
            yaz("[HATA]  " + ad + ": " + type(e).__name__ + ": " + str(e))

    def python_bilgisi():
        return "{} ({}, {})".format(platform.python_version(), platform.architecture()[0],
                                    "exe" if getattr(sys, "frozen", False) else "script")

    def paramiko_kontrol():
        if paramiko_ana_surum() >= 5:
            raise RuntimeError("paramiko " + paramiko.__version__ + ": 5.x eski SHA-1 SSH algoritmalarını "
                               "içermez (3560/3750/3850 vb. bağlanamaz). 'pip install \"paramiko<5\"' ile "
                               "yeniden derleyin")
        return "paramiko " + paramiko.__version__

    def netmiko_kontrol():
        import netmiko
        from netmiko.ssh_dispatcher import CLASS_MAPPER
        eksik = [t for t in ("cisco_ios", "cisco_nxos", "arista_eos", "extreme_exos", "autodetect")
                 if t not in CLASS_MAPPER]
        if eksik:
            raise RuntimeError("netmiko sürücüleri pakete girmemiş: " + ", ".join(eksik))
        return "netmiko " + getattr(netmiko, "__version__", "?") + " (Cisco IOS/NX-OS, Arista, EXOS sürücüleri var)"

    def algoritma_kontrol():
        ssh_ortamini_hazirla()
        tercih = paramiko.Transport._preferred_kex
        eski = [k for k in ("diffie-hellman-group1-sha1", "diffie-hellman-group14-sha1") if k in tercih]
        if ESKI_SSH_ALGORITMALARI and not eski:
            raise RuntimeError("eski SHA-1 anahtar değişimi (group1/group14) kullanılamıyor")
        return "eski cihaz algoritmaları: " + (", ".join(eski) or "kapalı")

    def cikti_kontrol():
        ornek = {"hostname": "TEST-SW", "ip": "10.0.0.1", "model": "M", "seri": "S1", "tip": "Cisco IOS / IOS-XE",
                 "kaynak": "Network taraması", "komsular": [], "diger_ipler": [], "haric_komsular": [],
                 "radius": [], "tacacs": [], "coklu_mac": []}
        with tempfile.TemporaryDirectory() as gecici:
            excel, harita, db = (os.path.join(gecici, a) for a in ("t.xlsx", "t.html", "t.db"))
            excel_kaydet(excel, [ornek], [("10.0.0.2", "deneme")], [["Bilgi", "deneme", "", "", ""]])
            toplu_excel_kaydet(os.path.join(gecici, "toplu.xlsx"), [{
                "etiket": "Deneme", "cihaz": 1, "basarisiz": 1, "excel": excel, "html": "",
                "satirlar": toplu_satirlar([ornek], [("10.0.0.2", "deneme")], [["Bilgi", "deneme", "", "", ""]])}])
            topoloji_yaz(harita, [ornek], "Deneme", [("10.0.0.2", "deneme")])
            taramayi_kaydet(db, {"deneme": 1}, "Deneme")
            okunan = onceki_taramayi_oku(db, "Deneme")[1]
            if okunan != {"deneme": 1} or any(os.path.getsize(f) == 0 for f in (excel, harita)):
                raise RuntimeError("Excel/HTML/geçmiş yazma-okuma doğrulanamadı")
        return "Excel, HTML harita ve geçmiş veritabanı yazılıp okunabiliyor"

    def klasor_kontrol():
        test = os.path.join(UYGULAMA_KLASORU, ".yazma_testi")
        with open(test, "w") as f:
            f.write("x")
        os.remove(test)
        return UYGULAMA_KLASORU + " (yazılabilir)"

    adim("Python", python_bilgisi)
    adim("Paramiko", paramiko_kontrol)
    adim("Netmiko", netmiko_kontrol)
    adim("SSH algoritmaları", algoritma_kontrol)
    adim("Çıktı dosyaları", cikti_kontrol)
    adim("Program klasörü", klasor_kontrol)
    mb = bellek_mb()
    if mb > 0:
        yaz(f"[TAMAM] Bellek ölçümü: {mb:.0f} MB kullanımda (bellek koruması çalışıyor)")
    else:
        yaz("[UYARI] Bellek ölçümü: ölçülemedi" + (f" ({BELLEK_HATASI})" if BELLEK_HATASI else "")
            + ". Bellek sınırı koruması çalışmaz; program bunun dışında normal kullanılabilir.")
    for ad in ("networks.txt", "credentials.txt"):
        yol = girdi_yolu(None, ad)
        yaz("[BİLGİ] " + ad + ": " + (yol if os.path.exists(yol) else "BULUNAMADI - " + yol + " konumuna koyun"))
    yaz("\n" + ("Kontrol BAŞARISIZ: " + ", ".join(hatalar) if hatalar else "Kontrol başarılı: her şey çalışır durumda."))
    return 1 if hatalar else 0


def eski_komsulari_ayikla(cihazlar):
    """
    Cihazda artık bulunmayan arayüzlerdeki komşuluk kayıtlarını (ör. stack'ten çıkarılan üyeden kalan eski
    CDP/LLDP kaydı) komşu listesinden çıkarıp 'hariç tutulanlar'a taşır. İki kontrol yapılır:
      1) kaydı veren cihazın yerel portu kendi arayüz listesinde var mı?
      2) komşu envanterdeyse, kayıttaki uzak port o cihazın arayüz listesinde var mı?
    Arayüz listesi alınamamış cihazlar için ve arayüz adı biçiminde olmayan portlar (MAC, açıklama vb.) için
    doğrulama yapılmaz (kayıt korunur). Dönüş: ayıklanan kayıt sayısı.
    """
    ip_idx, ad_idx = {}, {}
    for c in cihazlar:
        for ip in [c["ip"]] + list(c["diger_ipler"]):
            ip_idx[ip] = c
        ad_idx[kisa_ad(c["hostname"])] = c
    anahtarlar = {id(c): {port_anahtar(a) for a in c.get("arayuzler", [])} for c in cihazlar}

    def gecersiz(cihaz, port):
        return bool(anahtarlar[id(cihaz)]) and bool(ARAYUZ_BICIMI_RE.fullmatch(port.strip())) \
            and port_anahtar(port) not in anahtarlar[id(cihaz)]

    toplam = 0
    for c in cihazlar:
        kalan = []
        for k in c["komsular"]:
            neden = ""
            if gecersiz(c, k["yerel_port"]):
                neden = ("Arayüz bu cihazda yok: " + k["yerel_port"]
                         + " (stack'ten çıkarılan üyeden kalan eski CDP/LLDP kaydı olabilir)")
            else:
                hedef = ip_idx.get(k["komsu_ip"]) or ad_idx.get(kisa_ad(k["komsu"]))
                if hedef is not None and hedef is not c and gecersiz(hedef, k["uzak_port"]):
                    neden = ("Karşı arayüz " + hedef["hostname"] + " cihazında yok: " + k["uzak_port"]
                             + " (eski CDP/LLDP kaydı olabilir)")
            if neden:
                c.setdefault("haric_komsular", []).append(dict(k, neden=neden))
                toplam += 1
            else:
                kalan.append(k)
        c["komsular"] = kalan
    return toplam


def grup_isle(etiket, networkler, acik_ipler, tum_taranan, credentials, args, damga):
    """Tek bir etiketli network grubunu uçtan uca işler ve kendi Excel/HTML dosyalarını yazar."""
    t0 = sayac()
    yaz("\n" + "=" * 60)
    yaz(f"[GRUP] {etiket}   ({', '.join(str(n) for n in networkler)})")
    yaz("=" * 60)
    ag = AgKumesi(networkler)
    toplam_ip = sum(host_sayisi(n) for n in networkler)
    aktifler = sorted(ipaddress.ip_address(a) for a in acik_ipler if a in ag)
    yaz(f"[{etiket}] {toplam_ip} IP'den {len(aktifler)} tanesinde SSH portu açık.")

    kaynaklar = {str(ip): "Network taraması" for ip in aktifler}
    cihazlar, basarisizlar = cihazlari_topla(aktifler, credentials, args.threads, kaynaklar, etiket=etiket)
    ayiklanan = eski_komsulari_ayikla(cihazlar)           # keşif eski kayıtlara bakmasın

    if not args.kesif_yok:
        # Listedeki tüm network'ler 'denenmiş' sayılır: başka grubun cihazları bu dosyaya karışmaz
        kesif_yap(cihazlar, basarisizlar, tum_taranan, credentials, args.threads,
                  args.kesif_derinlik, etiket)

    # IP'ye göre sırala
    cihazlar.sort(key=lambda c: ipaddress.ip_address(c["ip"]))
    basarisizlar.sort(key=lambda b: ipaddress.ip_address(b[0]))

    # Aynı cihaza birden fazla IP'den ulaşıldıysa tek satırda birleştir
    tekil = {}
    for c in cihazlar:
        anahtar = (c["hostname"], c["seri"])
        if anahtar in tekil:
            tekil[anahtar]["diger_ipler"].append(c["ip"])
            if c.get("kaynak") == "Network taraması":
                tekil[anahtar]["kaynak"] = "Network taraması"
        else:
            tekil[anahtar] = c
    cihazlar = list(tekil.values())
    ayiklanan += eski_komsulari_ayikla(cihazlar)
    if ayiklanan:
        yaz(f"[{etiket}] [TEMİZLİK] {ayiklanan} eski komşuluk kaydı ayıklandı (cihazda artık bulunmayan arayüzler; "
            f"ayrıntı: 'Hariç Tutulan Komşular' sayfası)")

    degisiklikler, ozet = [], None
    if not args.gecmis_yok:
        ozet = gecmis_ozeti_olustur(cihazlar, basarisizlar, networkler)
        onceki_zaman, onceki = onceki_taramayi_oku(args.gecmis, etiket)
        if onceki:
            degisiklikler = farklari_bul(onceki, ozet)
            sayim = Counter(r[0] for r in degisiklikler if r[0] != "Uyarı")
            if sayim:
                yaz(f"[{etiket}] [FARK] {onceki_zaman} taramasına göre: " +
                    ", ".join(f"{t}: {n}" for t, n in sayim.items()))
            else:
                yaz(f"[{etiket}] [FARK] {onceki_zaman} taramasına göre değişiklik yok.")
                degisiklikler.append(["Bilgi", "Değişiklik yok", "", "", "Önceki tarama: " + onceki_zaman])
        else:
            degisiklikler = [["Bilgi", "İlk tarama", "", "",
                              "Karşılaştırılacak önceki tarama yok. Bir sonraki çalıştırmada "
                              "değişiklikler burada listelenir."]]

    os.makedirs(args.tarama_klasoru, exist_ok=True)          # birden fazla grup aynı anda çağırsa da güvenli
    temel = os.path.join(args.tarama_klasoru, f"{etiket}_envanter_{damga}")
    excel_dosyasi = temel + ".xlsx"
    excel_kaydet(excel_dosyasi, cihazlar, basarisizlar, degisiklikler)

    topoloji_dosyasi = ""
    if not args.topoloji_yok:
        topoloji_dosyasi = temel + "_topoloji.html"
        topoloji_yaz(topoloji_dosyasi, cihazlar, etiket, basarisizlar)

    if ozet is not None:
        taramayi_kaydet(args.gecmis, ozet, etiket)

    kesfedilen = sum(1 for c in cihazlar if c.get("kaynak", "").startswith("Komşu keşfi"))
    tipler = ", ".join(f"{t}: {n}" for t, n in sorted(Counter(c["tip"] for c in cihazlar).items()))
    yaz("\n" + "-" * 60 + "\n"
        f"[{etiket}] TAMAMLANDI ({sayac() - t0:.0f} sn)  |  SSH açık: {len(aktifler)}  |  "
        f"Envanter: {len(cihazlar)}  |  Başarısız: {len(basarisizlar)}\n"
        f"   Türler: {tipler or '-'}\n"
        f"   Komşu keşfiyle bulunan: {kesfedilen}  |  "
        f"Çoklu MAC'li port: {sum(len(c.get('coklu_mac', [])) for c in cihazlar)}  |  "
        f"Hariç tutulan komşu: {sum(len(c.get('haric_komsular', [])) for c in cihazlar)}\n"
        f"   Excel : {excel_dosyasi}" + (f"\n   Harita: {topoloji_dosyasi}" if topoloji_dosyasi else ""))
    return {"etiket": etiket, "cihaz": len(cihazlar), "basarisiz": len(basarisizlar),
            "excel": excel_dosyasi, "html": topoloji_dosyasi,
            "networkler": ", ".join(str(n) for n in networkler), "ssh_acik": len(aktifler), "kesif": kesfedilen,
            "turler": tipler, "sure": round(sayac() - t0),
            "satirlar": None if args.toplu_yok else toplu_satirlar(cihazlar, basarisizlar, degisiklikler)}


def grup_guvenli(etiket, *argumanlar):
    """Bir grupta beklenmedik hata olsa da diğer gruplar çalışmaya devam eder."""
    try:
        return grup_isle(etiket, *argumanlar)
    except Exception as e:
        yaz(f"[HATA] [{etiket}] grup işlenemedi: {type(e).__name__}: {e}")
        return {"etiket": etiket, "cihaz": 0, "basarisiz": 0, "excel": "", "html": "", "hata": str(e)}


def main():
    global PORT_TARAMA_THREAD, PORT_TARAMA_TIMEOUT, SSH_SEMAFOR, FAZ, MAKS_CRED_DENEME, DERIN_TARAMA
    parser = argparse.ArgumentParser(
        description="Cisco / Nexus / Arista / Extreme envanter aracı")
    parser.add_argument("-n", "--networks", default=None,
                        help="Network listesi dosyası (varsayılan: networks.txt - önce geçerli klasörde, "
                             "yoksa programın yanında aranır). Satır formatı: 10.1.1.0/24-Kat1_Insan Kaynaklari")
    parser.add_argument("-c", "--credentials", default=None,
                        help="Credential dosyası (varsayılan: credentials.txt - networks.txt gibi aranır)")
    parser.add_argument("-o", "--output", default=None,
                        help="Çıktı klasörü. Her tarama bunun altında Tarama_<tarih> klasörü açar; her etiket için "
                             "<etiket>_envanter_<tarih>.xlsx ve _topoloji.html oraya yazılır "
                             "(varsayılan: exe'de exe'nin klasörü, scriptte geçerli klasör)")
    parser.add_argument("--version", action="version", version=f"{PROGRAM_ADI} {PROGRAM_SURUMU}")
    parser.add_argument("--sifre-sor", action="store_true",
                        help="Credential'ı dosyadan okuma; kullanıcı adı ve şifreyi çalışma anında sor (şifre ekranda görünmez). "
                             "Alternatif: ENVANTER_KULLANICI ve ENVANTER_SIFRE ortam değişkenleri")
    parser.add_argument("--max-cred-deneme", type=int, default=0, metavar="N",
                        help="Bir cihazda en fazla N credential dene (0 = hepsi). Birden çok credential varsa, TACACS/RADIUS/AD "
                             "hesaplarının hatalı denemelerle kilitlenmesini önlemek için kullanın")
    parser.add_argument("--anonim", action="store_true",
                        help="--cihaz ile birlikte: ham çıktıdaki IP, MAC, seri no ve cihaz adlarını değiştirir (hata bildirirken "
                             "paylaşmak için; en iyi çaba, göndermeden önce gözden geçirin)")
    parser.add_argument("--ornek-olustur", action="store_true",
                        help="Örnek networks.example.txt ve credentials.example.txt dosyalarını oluşturup çık")
    parser.add_argument("--derin-yok", action="store_true",
                        help="Hızlı tarama: stack durumu, port-channel ve VLAN için ek komutları çalıştırma "
                             "(stack/modül/SFP listesi yine gelir; 'show inventory' zaten çekilir)")
    parser.add_argument("--toplu-yok", action="store_true",
                        help="Tüm grupları birleştiren 00_Tum_Envanter_<tarih>.xlsx dosyasını üretme")
    parser.add_argument("--tarih-klasoru-yok", action="store_true",
                        help="Tarihli alt klasör açma; dosyaları doğrudan çıktı klasörüne yaz (eski düzen)")
    parser.add_argument("--max-bellek", type=int, default=MAKS_BELLEK_MB,
                        help=f"Bellek sınırı MB; aşılırsa tanılama dosyası yazılıp program durdurulur "
                             f"(varsayılan: {MAKS_BELLEK_MB}, 0 = kapalı)")
    parser.add_argument("--cihaz", metavar="IP", default=None,
                        help="Yalnızca bu cihazı dene; komut çıktılarını (şifreler gizli) dosyaya kaydet")
    parser.add_argument("--komut", action="append", metavar="KOMUT", default=None,
                        help="--cihaz ile: bu okuma komutunu (show/display/get) çalıştırıp çıktısını kaydet; birden çok kez verilebilir. "
                             "Desteklenmeyen cihazlardan örnek toplamak içindir")
    parser.add_argument("--cihaz-tipi", metavar="SURUCU", default=None,
                        help="--komut ile: Netmiko sürücü adı (ör. hp_procurve, fortinet, hp_comware); verilmezse tür otomatik tespit edilir")
    parser.add_argument("--kontrol", action="store_true",
                        help="Kurulum/exe sağlık kontrolü: cihaza bağlanmadan paketlerin ve dosya yazmanın çalıştığını doğrular")
    parser.add_argument("-t", "--threads", type=int, default=SSH_THREAD,
                        help=f"Tüm gruplar toplamında eşzamanlı SSH bağlantı sayısı (varsayılan: {SSH_THREAD})")
    parser.add_argument("--grup-paralel", type=int, default=GRUP_PARALEL,
                        help=f"Aynı anda işlenen grup sayısı (varsayılan: {GRUP_PARALEL})")
    parser.add_argument("--port-thread", type=int, default=PORT_TARAMA_THREAD,
                        help=f"Port taramasında eşzamanlı kontrol sayısı (varsayılan: {PORT_TARAMA_THREAD})")
    parser.add_argument("--port-timeout", type=float, default=PORT_TARAMA_TIMEOUT,
                        help=f"Port kontrolü zaman aşımı, saniye (varsayılan: {PORT_TARAMA_TIMEOUT})")
    parser.add_argument("--max-host", type=int, default=MAX_HOST_VARSAYILAN,
                        help=f"Tek bir network'te izin verilen en fazla adres; fazlası atlanır "
                             f"(varsayılan: {MAX_HOST_VARSAYILAN} = /16)")
    parser.add_argument("--topoloji-yok", action="store_true",
                        help="Topoloji haritası (HTML) üretme")
    parser.add_argument("-a", "--ag", action="append", metavar="CIDR[-ETIKET]", default=None,
                        help="Yalnızca bu network'ü tara (networks.txt OKUNMAZ). Birden fazla kez verilebilir. "
                             "Örnek: --ag \"10.5.5.0/24-Kat7_Depo\". Etiket yoksa network adı dosya adı olur.")
    parser.add_argument("--kesif", action="store_true",
                        help="--ag ile birlikte komşu keşfini de aç (varsayılan: --ag kullanılınca kapalı)")
    parser.add_argument("--kesif-yok", action="store_true",
                        help="CDP/LLDP komşu keşfini kapat")
    parser.add_argument("--kesif-derinlik", type=int, default=5,
                        help="Komşu keşfi için en fazla tur sayısı (varsayılan: 5)")
    parser.add_argument("--gecmis", default=GECMIS_DB_VARSAYILAN,
                        help="Tarama geçmişi veritabanı (varsayılan: scriptin klasöründe envanter_gecmis.db)")
    parser.add_argument("--gecmis-yok", action="store_true",
                        help="Geçmişe kaydetme ve önceki taramayla karşılaştırma yapma")
    args = parser.parse_args()
    if args.kontrol:
        sys.exit(kendi_kendini_kontrol())
    if args.ornek_olustur:
        ornek_dosyalari_olustur()
        sys.exit(0)
    args.networks = girdi_yolu(args.networks, "networks.txt")
    if args.ag and not args.kesif:
        args.kesif_yok = True        # hedefli taramada başka network'lere taşmasın
    args.credentials = girdi_yolu(args.credentials, "credentials.txt")
    if args.output is None:
        args.output = UYGULAMA_KLASORU if getattr(sys, "frozen", False) else "."
    baslangic = datetime.now()
    damga = f"{baslangic:%Y%m%d_%H%M%S}"
    # Her tarama kendi tarihli klasörüne yazılır (Tarama_2026-12-06_14-30-05). Klasör, ilk dosya yazılırken
    # açılır: erken hata veya Ctrl+C ile biten çalıştırmalar boş klasör bırakmaz.
    args.tarama_klasoru = args.output if args.tarih_klasoru_yok \
        else os.path.join(args.output, f"Tarama_{baslangic:%Y-%m-%d_%H-%M-%S}")
    ssh_ortamini_hazirla()
    MAKS_CRED_DENEME = max(0, args.max_cred_deneme)
    DERIN_TARAMA = not args.derin_yok
    PORT_TARAMA_THREAD = max(1, args.port_thread)
    PORT_TARAMA_TIMEOUT = args.port_timeout
    args.threads = max(1, args.threads)
    SSH_SEMAFOR = threading.BoundedSemaphore(args.threads)
    durdur_bekci = bellek_bekcisi(args.max_bellek, args.output if args.cihaz else args.tarama_klasoru)

    if args.cihaz:
        try:
            credentials, _ = credentiallari_hazirla(args)
        except FileNotFoundError as e:
            sys.exit(f"[HATA] Dosya bulunamadı: {e.filename}\n       Alternatifler: --sifre-sor veya "
                     f"ENVANTER_KULLANICI / ENVANTER_SIFRE ortam değişkenleri.")
        if args.komut:
            sys.exit(numune_topla(args.cihaz, credentials, args.komut, args.cihaz_tipi, args.output, args.anonim))
        if args.cihaz_tipi:
            sys.exit("[HATA] --cihaz-tipi yalnızca --komut ile birlikte kullanılır.")
        sys.exit(tek_cihaz_dene(args.cihaz, credentials, args.output, args.anonim))
    if args.komut or args.cihaz_tipi:
        sys.exit("[HATA] --komut ve --cihaz-tipi, --cihaz IP ile birlikte kullanılır.")

    try:
        if args.ag:
            gruplar = network_satirlarini_coz(args.ag, args.max_host)
        else:
            gruplar = networkleri_yukle(args.networks, args.max_host)
        credentials, cred_kaynak = credentiallari_hazirla(args)
    except FileNotFoundError as e:
        sys.exit(f"[HATA] Dosya bulunamadı: {e.filename}" + (
            "\n       Alternatifler: --sifre-sor veya ENVANTER_KULLANICI / ENVANTER_SIFRE ortam değişkenleri."
            if e.filename == args.credentials else ""))

    if not gruplar:
        sys.exit("[HATA] networks.txt içinde geçerli network yok.")
    if not credentials:
        sys.exit("[HATA] credentials.txt içinde geçerli credential yok.")
    os.makedirs(args.output, exist_ok=True)

    # Günlük dosyası burada açılır (doğrulamalar geçti; erken hatalar klasör bırakmaz). Önceki satırlar da içine alınır.
    gunluk_ac(os.path.join(args.tarama_klasoru, f"tarama_{damga}.log"))
    gunluk_ozel(f"{PROGRAM_ADI} v{PROGRAM_SURUMU} | Python {sys.version.split()[0]} | paramiko "
                f"{getattr(paramiko, '__version__', '?')} | {sys.platform}")
    gunluk_ozel("Komut: " + " ".join(sys.argv))
    t0 = sayac()
    yaz(f"[*] {PROGRAM_ADI} v{PROGRAM_SURUMU}")
    if args.ag:
        yaz("[*] HEDEFLİ TARAMA: yalnızca --ag ile verilen network'ler taranıyor, networks.txt kullanılmadı"
            + ("" if args.kesif else "; komşu keşfi kapalı") + ".")
    else:
        yaz(f"[*] Network listesi: {os.path.abspath(args.networks)}")
    yaz(f"[*] Credential kaynağı: {cred_kaynak}")
    for etiket, nets in gruplar.items():
        yaz(f"    {etiket}: " + ", ".join(f"{n} ({sayi_yaz(host_sayisi(n))} adres)" for n in nets))
    yaz(f"[*] {len(gruplar)} grup, {sum(len(n) for n in gruplar.values())} network, "
        f"{len(credentials)} credential yüklendi.")
    tum_taranan = AgKumesi(n for nets in gruplar.values() for n in nets)      # bellekte adres listesi tutulmaz
    yaz(f"[*] Sonuçlar bu klasöre yazılacak: {os.path.abspath(args.tarama_klasoru)}")
    if not args.kesif_yok:
        yaz(f"[BİLGİ] Komşu keşfi AÇIK: CDP/LLDP ile bulunan cihazlar, listedeki network'lerin dışında olsa bile "
            f"credential'larınızla denenir (en fazla {args.kesif_derinlik} tur). Kapatmak için: --kesif-yok")
    if len(credentials) > 1 and not MAKS_CRED_DENEME:
        yaz(f"[UYARI] {len(credentials)} credential tanımlı: kimlik doğrulaması başarısız olan her cihazda sıradakiler denenir. "
            f"TACACS/RADIUS/AD hesapları birkaç hatalı denemede kilitlenebilir. Sınırlamak için: --max-cred-deneme 2")

    # 1) Tüm network'lerin portları tek seferde, tek havuzda, parça parça taranır
    birlesik = list(ipaddress.collapse_addresses(n for nets in gruplar.values() for n in nets))
    toplam_ip = sum(host_sayisi(n) for n in birlesik)
    yaz(f"[*] {sayi_yaz(toplam_ip)} IP adresi taranıyor (TCP/{SSH_PORT}, {PORT_TARAMA_THREAD} eşzamanlı)...")
    if toplam_ip > 20000:
        yaz(f"    En kötü durumda yaklaşık {toplam_ip / PORT_TARAMA_THREAD * PORT_TARAMA_TIMEOUT / 60:.0f} dk "
            f"sürebilir (yanıt vermeyen IP'ler zaman aşımına kadar beklenir).")
    t_port = sayac()
    FAZ = "port taraması"
    acik_ipler = acik_portlari_tara((str(ip) for n in birlesik for ip in n.hosts()), toplam_ip)
    yaz(f"[*] SSH portu açık {len(acik_ipler)} cihaz bulundu ({sayac() - t_port:.1f} sn).")

    # 2) Gruplar paralel işlenir; toplam SSH oturumu --threads ile sınırlıdır
    FAZ = "cihazlardan veri toplama"
    paralel = max(1, min(len(gruplar), args.grup_paralel))
    ex = ThreadPoolExecutor(max_workers=paralel)
    isler = [ex.submit(grup_guvenli, etiket, nets, acik_ipler, tum_taranan, credentials, args, damga)
             for etiket, nets in gruplar.items()]
    try:
        sonuclar = [i.result() for i in isler]
        ex.shutdown()
    except KeyboardInterrupt:
        # Ctrl+C: tamamlanan gruplar zaten kendi dosyalarını yazdı; onlarla (kısmi) toplu Excel de yazılır.
        for i in isler:
            i.cancel()
        ex.shutdown(wait=False)
        yaz("\n[!] Durduruldu. Tamamlanan gruplar kaydediliyor...")
        sonuclar = []
        for etiket, i in zip(gruplar, isler):
            if i.done() and not i.cancelled() and i.exception() is None:
                sonuclar.append(i.result())
            else:
                sonuclar.append({"etiket": etiket, "cihaz": 0, "basarisiz": 0, "excel": "", "html": "",
                                 "hata": "tamamlanmadı (tarama yarıda kesildi)", "satirlar": None})
        kismi_dosya = toplu_yaz(args, sonuclar, damga, baslangic, kismi=True)
        yaz(f"[!] {sum(1 for r in sonuclar if r['excel'])} / {len(sonuclar)} grup tamamlandı."
            + (f" Kısmi toplu Excel: {kismi_dosya}" if kismi_dosya else ""))
        yaz(f"[!] Günlük: {os.path.join(args.tarama_klasoru, f'tarama_{damga}.log')}")
        durdur_bekci.set()
        raise

    toplu_dosya = toplu_yaz(args, sonuclar, damga, baslangic)
    for r in sonuclar:
        r.pop("satirlar", None)                  # satır listeleri bellekten bırakılır

    yaz("\n" + "=" * 60)
    yaz(f"ÖZET  (toplam süre: {sayac() - t0:.0f} sn)")
    yaz("=" * 60)
    for r in sonuclar:
        yaz(f"{r['etiket']}: {r['cihaz']} cihaz, {r['basarisiz']} başarısız" +
            (f"   HATA: {r['hata']}" if r.get("hata") else ""))
        if r["excel"]:
            yaz(f"   {r['excel']}")
        if r["html"]:
            yaz(f"   {r['html']}")
    yaz("=" * 60)
    if toplu_dosya:
        yaz(f"Toplu Excel : {toplu_dosya}")
    if any(r["excel"] for r in sonuclar):
        yaz(f"Tüm sonuçlar: {os.path.abspath(args.tarama_klasoru)}")
    FAZ = "tamamlandı"
    yaz(f"Günlük      : {os.path.join(args.tarama_klasoru, f'tarama_{damga}.log')}")
    durdur_bekci.set()
    gunluk_kapat()


def toplu_yaz(args, sonuclar, damga, baslangic, kismi=False):
    """Toplu Excel'i yazar ve günlüğe/konsola bilgi verir. Dönüş: dosya yolu (yazılmadıysa veya hata olduysa '')."""
    if args.toplu_yok or not any(r.get("satirlar") for r in sonuclar):
        return ""
    dosya = os.path.join(args.tarama_klasoru, f"00_Tum_Envanter_{damga}" + ("_KISMI" if kismi else "") + ".xlsx")
    yaz(f"[*] {len(sonuclar)} grubun envanteri tek Excel'de birleştiriliyor...")
    t_toplu = sayac()
    try:
        sonuc = toplu_excel_kaydet(dosya, sonuclar, baslangic, kismi)
    except Exception as e:
        yaz(f"[HATA] Toplu Excel yazılamadı (grup dosyaları etkilenmedi): {type(e).__name__}: {e}")
        gunluk_ozel(traceback.format_exc())
        return ""
    yaz(f"[OK] Toplu Excel: {sonuc['cihaz']} cihaz satırı ({sonuc['benzersiz']} benzersiz), {sayac() - t_toplu:.0f} sn")
    if sonuc["cihaz"] != sonuc["benzersiz"]:
        yaz(f"[BİLGİ] {sonuc['cihaz'] - sonuc['benzersiz']} cihaz birden fazla grupta görüldü; "
            f"'Tüm Envanter' sayfasının son sütununda hangi gruplarda olduğu yazılı.")
    for ad in sonuc["kesilen"]:
        yaz(f"[UYARI] '{ad}' sayfası Excel'in {EXCEL_MAKS_SATIR:,} satır sınırını aştı; fazlası yazılmadı. "
            f"Tam veri için grup dosyalarına bakın.".replace(",", "."))
    return dosya


def giris():
    """Komut satırı girişi. exe'ye çift tıklanınca (argümansız) pencere kapanmadan önce Enter bekler."""
    cift_tik = getattr(sys, "frozen", False) and len(sys.argv) == 1
    for akim in (sys.stdout, sys.stderr):                # konsol kodlamasından kaynaklı çökmeleri önle
        try:
            akim.reconfigure(errors="replace")
        except Exception:
            pass
    kod = 0
    try:
        main()
    except SystemExit as e:
        if isinstance(e.code, str):
            print(e.code, file=sys.stderr)
            kod = 1
        else:
            kod = e.code or 0
    except KeyboardInterrupt:
        print("\n[!] Kullanıcı tarafından durduruldu.")
        gunluk_ozel("Kullanıcı tarafından durduruldu (Ctrl+C).")
        kod = 130
    except Exception:
        traceback.print_exc()
        gunluk_ozel(traceback.format_exc())
        kod = 1
    if cift_tik:
        try:
            input("\nÇıkmak için Enter'a basın...")
        except EOFError:
            pass
    gunluk_kapat()
    if kod == 130:                       # Ctrl+C: arka plandaki SSH işleri beklenmeden çık
        try:
            sys.stdout.flush()
        except Exception:
            pass
        zorla_cik(kod)
    sys.exit(kod)


if __name__ == "__main__":
    giris()
