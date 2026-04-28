LOG_INFO = 1
LOG_WARNING = 2
LOG_ERROR = 3
LOG_SUCCESS = 4
LOG_DEBUG = 100

REPORT_SUCCESS = "Report success"
DONT_NEED_REPORT = "Don't need report"
REPORT_FAIL = "Report failure"
CONSIDER_PASS_KEYWORD_LIST = ['consider pass','rerun pass','re-run pass','rerun: pass']

TEST_PLANS = {
    "long_regression": [
        "Long-Regression-Phase2",
        "Long-Performance-FDD",
        "Long-Stability-99xx",
        "Stress-99xx-Phase2"
    ],
    "regression": [
        "Nightly-Regression-Phase2",
        "Performance-FDD",
        "Stability-99xx",
        "Stress-99xx-Phase2"
    ],
    'lte_stack': ["Verizon-eFemto-Phase-2","QaTesting"],
    "4g_5g_combo": ["Verizon-eFemto4"]
}

TEST_STATUS_FAIL = "f"
TEST_STATUS_BLOCKED = "b"
TEST_STATUS_PASSED = "p"
TEST_STATUS_NOT_RUN = "n"

FGSG2 = "FGSG2-"
VLCSQA = "VLCSQA-"