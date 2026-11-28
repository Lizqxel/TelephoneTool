"""通話集計の調査用ログ。

app.log とは別に、ツールと同じフォルダの call_statistics.log にも書く（app.log は大きく、顧客情報も入るため、
集計の様子だけを小さなファイルで送ってもらえるようにする）。顧客名・電話番号・住所・管理番号などは書かない。
"""

import logging
from logging.handlers import RotatingFileHandler

LOG_FILE = "call_statistics.log"

log = logging.getLogger("call_statistics")


def _attach_file_handler():
    if any(getattr(h, "_call_statistics", False) for h in log.handlers):
        return
    try:
        handler = RotatingFileHandler(LOG_FILE, maxBytes=5 * 1024 * 1024, backupCount=2, encoding="utf-8", delay=True)
    except OSError:
        return  # 書けない場所でも集計は止めない（app.log には残る）
    handler._call_statistics = True
    handler.setFormatter(logging.Formatter("%(asctime)s - %(levelname)s - %(message)s"))
    log.addHandler(handler)
    log.setLevel(logging.INFO)


_attach_file_handler()
