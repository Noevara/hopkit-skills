"""创新方案探索（TRIZ）：写一个技术问题，Hopkit 的专利服务结合专利数据库和 TRIZ 方法，给出推荐的解决思路、
约 3 个技术方向和每个方向的具体方案（新提出的带 TRIZ 原理，参考已有专利的附参考专利），出 Word 和 md。

  doctor              检查运行环境、Hopkit 密钥和专利服务（只查询，不扣费）
  check               出一次方案。每次约 ¥15，约 5 分钟；费用超过 ¥10，先停下等用户同意后加 --confirm
"""

import sys

from zy_solution import main

if __name__ == "__main__":
    sys.exit(main(cost=False))
