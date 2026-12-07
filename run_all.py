"""四平台主串联脚本：按表格每行依次执行 AppsFlyer -> AppLovin MAX -> AdMob -> Firebase。"""
from ad_shenbao.runner import run_cli

if __name__ == "__main__":
    raise SystemExit(run_cli("四平台全链路自动申报主程序", fixed_platforms=None))
