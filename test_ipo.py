import unittest

import pandas as pd
import ipo_watch as ipo


class DisclosureTests(unittest.TestCase):
    def test_lockup_display(self):
        cases = [(0, "0.00%"), (0.000025, "<0.01%"), (0.00009999, "<0.01%"),
                 (0.0001, "0.01%"), (0.00163934, "0.16%"), (1, "100.00%"), (pd.NA, "")]
        for value, expected in cases:
            self.assertEqual(ipo.format_lockup(value), expected)

    def test_lockup_precision(self):
        rows = pd.DataFrame([{"의무보유확약_계": 79929600, "의무보유확약_미확약": 79927600,
                              "의무확약비율_전": 0, "의무확약비율_후": 2000/1220000}])
        values = ipo.original_ratios(rows).iloc[0]
        self.assertEqual(values["의무확약비율(전)"], 2000/79929600)
        self.assertEqual(values["의무확약비율(후)"], 2000/1220000)

    def test_demand(self):
        text = ("수요예측 참여 내역 " + " ".join(["주석"] * 4000)
                + " 수량 100 200 700 1,000 경쟁률(주2) 1 2 7 10 주1) 설명 "
                "의무보유 확약기간별 수요예측 참여내역 미확약 1 100 900 8 800 910 "
                "15일 확약 0 0 0 2 200 910 합 계 1 100 900 10 1,000 910 (라) 주당")
        self.assertEqual(ipo.extract_demand_competition(text)[0], 10)
        self.assertEqual(ipo.extract_lockup_ratio(text)[:3], (0.2, 1000, 800))
        self.assertTrue(pd.isna(ipo.extract_lockup_ratio(text.replace("10 1,000", "10 1,001"))[0]))

    def test_allocation(self):
        for space in ["", " ", "\n"]:
            text = (f"기관투자자 보호예수ㆍ의무보유확약{space}기간별 배정현황 "
                    "미확약 634,500 99.5 계 637,500 100.0 6. 사전청약")
            self.assertAlmostEqual(ipo.extract_final_lockup_ratio(text)[0], 3000 / 637500)
        self.assertTrue(pd.isna(ipo.extract_final_lockup_ratio("의무보유확약기간별 배정현황 계 100 100")[0]))

    def test_corrected_price(self):
        text = "상장예정주식수는 13,896,900주로 변경되었습니다."
        self.assertAlmostEqual(ipo.extract_market_cap(text, 8000)[0], 1111.752)


if __name__ == "__main__":
    unittest.main()
