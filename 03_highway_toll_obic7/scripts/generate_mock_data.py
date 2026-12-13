#!/usr/bin/env python3
"""Generate mock data for testing the OBIC7 CSV generator in the portfolio."""

import json
from pathlib import Path

def generate_mock_json(output_path: Path):
    data = {
        "source_filename": "dummy_invoice.pdf",
        "invoice_date": "2026-11-20",
        "payment_date": "2026-12-27",
        "driving_month": "2026-10",
        "total_usage": 150000,
        "vehicle_discount_total": -30000,
        "special_discount": -5000,
        "final_invoice_amount": 115000,
        "cards": [
            {"card_number": f"0000-0000-00{i:02d}", "vehicle_number": f"品川 300 あ {i:04d}", "usage_count": 10, "usage_amount": 12500, "vehicle_discount": -2500}
            for i in range(1, 13)
        ]
    }
    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f"Mock JSON created at: {output_path}")

def generate_mock_master(output_path: Path):
    master_csv = [
        "card_number,vehicle_number,group,display_order,target_row",
        "0000-0000-0001,品川 300 あ 0001,本社,1,31",
        "0000-0000-0002,品川 300 あ 0002,本社,2,32",
        "0000-0000-0003,品川 300 あ 0003,本社,3,33",
        "0000-0000-0004,品川 300 あ 0004,本社,4,34",
        "0000-0000-0005,品川 300 あ 0005,本社,5,35",
        "0000-0000-0006,品川 300 あ 0006,本社,6,36",
        "0000-0000-0007,品川 300 あ 0007,A営業所,7,39",
        "0000-0000-0008,品川 300 あ 0008,A営業所,8,40",
        "0000-0000-0009,品川 300 あ 0009,A営業所,9,41",
        "0000-0000-0010,品川 300 あ 0010,B営業所,10,46",
        "0000-0000-0011,品川 300 あ 0011,B営業所,11,47",
        "0000-0000-0012,品川 300 あ 0012,B営業所,12,48"
    ]
    with open(output_path, "w", encoding="utf-8-sig") as f:
        f.write("\n".join(master_csv))
    print(f"Mock Master CSV created at: {output_path}")

if __name__ == "__main__":
    import os
    os.makedirs("references", exist_ok=True)
    generate_mock_master(Path("references/sample_vehicle_master.csv"))
    generate_mock_json(Path("mock_input.json"))
    print("Run the script using: python scripts/generate_excel.py --input mock_input.json --output-dir .")