"""研发降本：写要降本的产品或工艺和要求，Hopkit 的专利服务在保证性能、可靠性和安全性的前提下，结合专利数据库和
TRIZ 方法给出降低物料、制造或维护成本的思路、技术方向和具体方案，出 Word 和 md。

  doctor              检查运行环境、Hopkit 密钥和专利服务（只查询，不扣费）
  check               出一次方案。每次约 ¥15，约 5 分钟；费用超过 ¥10，先停下等用户同意后加 --confirm
"""

import sys

from zy_solution import main

if __name__ == "__main__":
    sys.exit(main(cost=True))
