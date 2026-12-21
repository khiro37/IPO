import unittest

import pandas as pd
import ipo_watch as ipo


class DisclosureTests(unittest.TestCase):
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
