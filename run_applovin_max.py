"""AppLovin MAX 独立运行脚本（本地 Chrome + Playwright）。"""
from ad_shenbao.runner import run_cli

if __name__ == "__main__":
    raise SystemExit(run_cli("AppLovin MAX 自动申报独立脚本", fixed_platforms=("applovin_max",)))
