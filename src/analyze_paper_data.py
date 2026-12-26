"""Data cleaning, reconciliation, and CIA exposure analysis for:
Jones, Williams, Anthi (2026), 'The anatomy of an access control reader: a cybersecurity perspective',
Journal of Cybersecurity, 12(1), 1-22.
All input values are taken directly from Table 1 (p. 10) and Sections 'Data sheet review' (pp. 6-9)
and 'Technology and cybersecurity review' (pp. 10-17).
"""

import csv
import json
from pathlib import Path

# Raw Table 1 (page 10) transcribed directly from the paper
RAW_TABLE_1 = [
    {"reader": "HID Mini Prox", "vendor": "HID Global", "BT": 0, "SC": 0, "125": 1, "Other": "", "W": 1, "C": 1, "O": 0, "S": 0, "L": 1, "B": 1, "T": 0, "K": 0},
    {"reader": "HID iCLASS SE R10", "vendor": "HID Global", "BT": 0, "SC": 1, "125": 0, "Other": "", "W": 1, "C": 1, "O": 0, "S": 0, "L": 1, "B": 1, "T": 0, "K": 0},
    {"reader": "HID iCLASS SE RMK40", "vendor": "HID Global", "BT": 0, "SC": 1, "125": 1, "Other": "Magnetic Stripe", "W": 1, "C": 1, "O": 0, "S": 0, "L": 1, "B": 1, "T": 0, "K": 1},
    {"reader": "HID iCLASS SE RKLB40", "vendor": "HID Global", "BT": 0, "SC": 1, "125": 0, "Other": "Fingerprint", "W": 1, "C": 1, "O": 0, "S": 0, "L": 1, "B": 1, "T": 1, "K": 0},
    {"reader": "HID Signo 20K Reader", "vendor": "HID Global", "BT": 1, "SC": 1, "125": 1, "Other": "", "W": 1, "C": 0, "O": 0, "S": 0, "L": 1, "B": 1, "T": 0, "K": 0},
    {"reader": "HID Signo Biometric Reader 25B", "vendor": "HID Global", "BT": 1, "SC": 1, "125": 0, "Other": "Fingerprint", "W": 0, "C": 0, "O": 1, "S": 0, "L": 1, "B": 1, "T": 0, "K": 0},
    {"reader": "3millID 3MIL-R11330", "vendor": "3millID", "BT": 1, "SC": 1, "125": 1, "Other": "", "W": 1, "C": 1, "O": 1, "S": 0, "L": 1, "B": 1, "T": 0, "K": 0},
    {"reader": "3millID 3MIL-R11325", "vendor": "3millID", "BT": 1, "SC": 1, "125": 1, "Other": "", "W": 1, "C": 1, "O": 1, "S": 0, "L": 1, "B": 1, "T": 0, "K": 1},
    {"reader": "Allegion/Schlage MTB11", "vendor": "Allegion/Schlage", "BT": 0, "SC": 1, "125": 1, "Other": "", "W": 1, "C": 1, "O": 1, "S": 0, "L": 1, "B": 1, "T": 0, "K": 0},
    {"reader": "Allegion/Schlage MTKB15", "vendor": "Allegion/Schlage", "BT": 0, "SC": 1, "125": 1, "Other": "", "W": 1, "C": 1, "O": 1, "S": 0, "L": 1, "B": 1, "T": 0, "K": 1},
    {"reader": "Farpointe Data P500", "vendor": "Farpointe Data", "BT": 0, "SC": 0, "125": 1, "Other": "", "W": 1, "C": 1, "O": 0, "S": 0, "L": 1, "B": 1, "T": 0, "K": 0},
    {"reader": "Farpointe Data CSR-6.4L", "vendor": "Farpointe Data", "BT": 1, "SC": 1, "125": 0, "Other": "", "W": 1, "C": 1, "O": 1, "S": 0, "L": 1, "B": 1, "T": 0, "K": 1},
    {"reader": "STid ARC16/BT Easyline", "vendor": "STid", "BT": 1, "SC": 1, "125": 0, "Other": "", "W": 1, "C": 1, "O": 1, "S": 1, "L": 1, "B": 1, "T": 0, "K": 0},
    {"reader": "STid ARCS-B/BT Easyline", "vendor": "STid", "BT": 1, "SC": 1, "125": 0, "Other": "", "W": 1, "C": 1, "O": 1, "S": 1, "L": 1, "B": 1, "T": 0, "K": 1},
    {"reader": "WaveLynx ET-10", "vendor": "WaveLynx", "BT": 1, "SC": 1, "125": 1, "Other": "", "W": 1, "C": 0, "O": 1, "S": 0, "L": 1, "B": 1, "T": 0, "K": 0},
    {"reader": "WaveLynx ET-25", "vendor": "WaveLynx", "BT": 1, "SC": 1, "125": 1, "Other": "", "W": 1, "C": 0, "O": 0, "S": 1, "L": 1, "B": 1, "T": 0, "K": 1},
]

# Reconciled / cleaned dataset cross-checked strictly against prose descriptions in pp. 7-9:
# 1) HID iCLASS SE R10 (p. 7): later variants also read 125kHz and support OSDP.
# 2) HID iCLASS SE RKLB40 (p. 7): keypad is provided; plug-in module supports OSDP.
# 3) HID Signo 20K Reader (p. 7): explicitly features keypad ('20K', 'also features a keypad').
# 4) WaveLynx ET-10 (p. 9): transmits via Wiegand, Clock and Data, and OSDP.
# 5) WaveLynx ET-25 (p. 9): transmits via Wiegand, Clock and Data, and OSDP (fixes misaligned SSCP mark in Table 1).
CLEAN_FIXES = {
    "HID iCLASS SE R10": {"125": 1, "O": 1},
    "HID iCLASS SE RKLB40": {"O": 1, "K": 1},
    "HID Signo 20K Reader": {"K": 1},
    "WaveLynx ET-10": {"C": 1},
    "WaveLynx ET-25": {"C": 1, "O": 1, "S": 0},
}

FEATURE_COLS = ["BT", "SC", "125", "W", "C", "O", "S", "L", "B", "T", "K"]


def apply_cleaning(rows):
    cleaned = []
    for row in rows:
        item = dict(row)
        if item["reader"] in CLEAN_FIXES:
            item.update(CLEAN_FIXES[item["reader"]])
        cleaned.append(item)
    return cleaned


def compute_feature_stats(rows):
    n = len(rows)
    stats = {}
    for col in FEATURE_COLS:
        cnt = sum(r[col] for r in rows)
        stats[col] = {"count": cnt, "pct": round(100.0 * cnt / n, 2)}
    other_cnt = sum(1 for r in rows if r["Other"])
    stats["Other"] = {"count": other_cnt, "pct": round(100.0 * other_cnt / n, 2)}
    return stats


def compute_exposure_profile(row):
    """Deterministic interface-exposure index (0-10 scale) extending Fig. 24 + Fig. 25.
    Higher score = larger attack surface / higher reliance on legacy unencrypted interfaces.
    Not a live ML prediction; purely a structural metric derived from supported interfaces & CIA analysis.
    """
    # Air interface (max 4.5): legacy 125kHz / MagStripe (+3.0), BT opacity/DoS (+1.0), SC (+0.5 if no biometric/strict)
    air = 0.0
    if row["125"] or row["Other"] == "Magnetic Stripe":
        air += 3.0
    if row["BT"]:
        air += 1.0
    if row["SC"]:
        air += 0.5

    # Panel interface (max 4.0): plain-text Wiegand/C&D without OSDP/SSCP (+4.0),
    # Wiegand/C&D co-existing with OSDP/SSCP (+2.5 backward-compatibility risk), OSDP/SSCP-only (+1.0 residual bus DoS)
    has_legacy_panel = bool(row["W"] or row["C"])
    has_secure_panel = bool(row["O"] or row["S"])
    if has_legacy_panel and not has_secure_panel:
        panel = 4.0
    elif has_legacy_panel and has_secure_panel:
        panel = 2.5
    else:
        panel = 1.0

    # Internal UI / backdoor surface (max 1.5): Keypad PIN-only/default PIN risk (+1.0), Text display leakage (+0.5)
    ui = (1.0 if row["K"] else 0.0) + (0.5 if row["T"] else 0.0)

    total = round(air + panel + ui, 2)
    if total >= 6.5:
        tier = "Cao (Legacy / Rủi ro kép)"
    elif total >= 4.0:
        tier = "Trung bình (Đa giao thức chuyển tiếp)"
    else:
        tier = "Thấp (Chỉ truyền thông mã hóa / Sinh trắc)"
    return {"air": air, "panel": panel, "ui": ui, "total": total, "tier": tier}


def main():
    cleaned = apply_cleaning(RAW_TABLE_1)
    raw_stats = compute_feature_stats(RAW_TABLE_1)
    clean_stats = compute_feature_stats(cleaned)

    # Vendor breakdown
    vendors = {}
    for r in cleaned:
        vendors[r["vendor"]] = vendors.get(r["vendor"], 0) + 1

    # Exposure profiles on cleaned dataset
    profiles = []
    for r in cleaned:
        prof = compute_exposure_profile(r)
        profiles.append({"reader": r["reader"], "vendor": r["vendor"], **prof})

    tier_counts = {}
    for p in profiles:
        tier_counts[p["tier"]] = tier_counts.get(p["tier"], 0) + 1

    # Case study (pp. 19-20): Multi-tech reader (125kHz + SC) in Wiegand vs Hardened OSDP Secure Channel
    wiegand_case = compute_exposure_profile({"125": 1, "SC": 1, "BT": 0, "Other": "", "W": 1, "C": 0, "O": 0, "S": 0, "K": 0, "T": 0})
    osdp_hardened_case = compute_exposure_profile({"125": 0, "SC": 1, "BT": 0, "Other": "", "W": 0, "C": 0, "O": 1, "S": 0, "K": 0, "T": 0})

    summary = {
        "n_readers": len(RAW_TABLE_1),
        "n_vendors": len(vendors),
        "vendors": vendors,
        "raw_stats": raw_stats,
        "clean_stats": clean_stats,
        "cleaned_rows": cleaned,
        "exposure_profiles": profiles,
        "tier_counts": tier_counts,
        "case_study": {
            "legacy_wiegand_125": wiegand_case,
            "hardened_osdp_sc": osdp_hardened_case,
        },
    }

    root = Path(__file__).resolve().parent.parent
    data_dir = root / "data"
    data_dir.mkdir(parents=True, exist_ok=True)

    # Export digitized raw Table 1 CSV
    csv_cols = ["reader", "vendor", "BT", "SC", "125", "Other", "W", "C", "O", "S", "L", "B", "T", "K"]
    raw_csv_path = data_dir / "raw_table1_16_readers.csv"
    with raw_csv_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=csv_cols)
        writer.writeheader()
        writer.writerows(RAW_TABLE_1)

    # Export cleaned CSV with CIA exposure components and tiers
    clean_csv_cols = csv_cols + ["air_score", "panel_score", "ui_score", "total_score", "tier"]
    clean_csv_path = data_dir / "cleaned_table1_16_readers.csv"
    with clean_csv_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=clean_csv_cols)
        writer.writeheader()
        for r, p in zip(cleaned, profiles):
            writer.writerow({
                **r,
                "air_score": p["air"],
                "panel_score": p["panel"],
                "ui_score": p["ui"],
                "total_score": p["total"],
                "tier": p["tier"],
            })

    out_path = data_dir / "analysis_summary.json"
    out_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Saved {raw_csv_path}, {clean_csv_path}, and {out_path}")
    print("Raw stats:", json.dumps(raw_stats, ensure_ascii=False))
    print("Clean stats:", json.dumps(clean_stats, ensure_ascii=False))
    print("Tier counts:", json.dumps(tier_counts, ensure_ascii=False))
    print("Case study Wiegand+125 vs Hardened OSDP+SC:", wiegand_case, "->", osdp_hardened_case)


if __name__ == "__main__":
    main()
