"""Hesap grubu adlandırma ve YMM/denetim risk kategorizasyonu."""

from __future__ import annotations

SIFIR_BAKIYE_HESAP_GRUPLARI: tuple[str, ...] = ("12", "13", "15", "32", "33", "34")

_GROUP_MAP: dict[str, str] = {
    "12": "Ticari Alacaklar (12x)",
    "13": "Diğer Alacaklar (13x)",
    "15": "Stoklar / Avanslar (15x)",
    "32": "Ticari Borçlar (32x)",
    "33": "Diğer Borçlar (33x)",
    "34": "Alınan Avanslar (34x)",
}


def get_account_group_title(account_code: str) -> str:
    """Hesap koduna göre muhasebe hesap grubu tanımını döner."""
    prefix_2 = account_code[:2]
    return _GROUP_MAP.get(prefix_2, f"Diğer Cari Grup ({prefix_2}x)")


def categorize_risk(account_code: str, balance: float) -> str:
    """Hesap kodu ve bakiye yönüne göre denetim/risk notu üretir."""
    code_3 = account_code[:3]
    if code_3 in ("101", "103"):
        return "Portföyde unutulmuş evrak / zaman aşımı riski. Banka ve kasa sayımı teyidi gerekli."
    if code_3 in ("120", "320"):
        if balance > 0:
            return (
                "12 aydır tahsil edilmeyen alacak. "
                "TTK/VUK 322-323 şüpheli alacak / zamanaşımı kontrolü."
            )
        if balance < 0:
            return (
                "Ters bakiye veya tasfiye edilmemiş ticari borç. "
                "671/679 gelirleşme riski ve mutabakat kontrolü."
            )
        return "Bakiye sıfır; 12+ aydır işlem yok. ERP hesap kartı kapatma / pasifize etme adayı."
    if code_3 in ("131", "331"):
        return "Ortaklar cari hesabı. KVK md. 12 örtülü sermaye ve KVK md. 13 adat faizi/KDV riski."
    if code_3 in ("159", "340"):
        return "Kapanmamış sipariş avansı. Fatura/irsaliye intikali veya iptal/tasfiye kontrolü."
    if code_3 in ("195", "196"):
        return "Personele rücu / bordrolaştırma veya giderleştirme bekleyen açık iş avansı."
    if code_3 == "258":
        return "Aktifleştirilmemiş yatırım. Geçici kabul ve amortisman başlangıcı kontrolü."
    if code_3 in ("180", "280", "380", "480"):
        return "Dönemsellik ilkesi gereği cari dönem sonuç (600/700) hesaplarına virman gecikmesi."
    if account_code.startswith("1") and balance < 0:
        return "Aktif karakterli hesap alacak bakiyesi veriyor (Ters bakiye anomalisi)."
    if account_code.startswith("3") and balance > 0:
        return "Pasif karakterli hesap borç bakiyesi veriyor (Ters bakiye anomalisi)."
    return "12 aydır işlem görmeyen bakiye. Mutabakat ve tasfiye teyidi gerekir."
