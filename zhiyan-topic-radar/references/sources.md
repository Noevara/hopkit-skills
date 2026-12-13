# 信源怎么配

## 预设（`init --preset` 用，逗号隔开）

| 预设 | 里面有什么 | 适合 |
|------|-----------|------|
| 学术动态 | 按关键词查最新论文（OpenAlex，各学科都有，中文论文收得少一些） | **所有人默认** |
| 中文新闻 | 中新网 6 个频道、36氪、IT之家，只留命中关键词的 | **所有人默认** |
| AI热点 | AIHOT AI 日报（每天的精选 + 热点榜）、量子位 | 讲 AI 工具、AI 新闻的 |
| AI论文 | arXiv cs.CL / cs.AI / cs.LG 最新 100 篇 | 讲 AI 论文解读的 |
| 科研综合 | Nature、Science 新闻 | 讲科研圈新闻、科学传播的 |
| 科研生涯 | Nature Careers（读博、求职、导师、心理健康），看近 14 天 | 讲读博、科研生活的硕博 |
| 科技数码 | 少数派、IT之家 | 讲数码、效率工具的 |
| 财经 | 中新网财经、经济观察网、36氪（只留命中）、Nature 经济学 | 讲理财、职场财务、经济的 |
| 医疗 | 中新网健康、NEJM、The Lancet、JAMA 在线优先、Nature Medicine、STAT 医药新闻 | 医生、护士、药学、健康科普 |
| 法律 | 中新网法治、中新网国内和社会（只留命中）、Nature 法律 | 律师、法务、普法 |
| 教育 | 中新网教育、EdSurge（教育科技）、The 74（基础教育）、Nature 教育 | 老师、家长、教育从业者 |
| 互联网 | 36氪、钛媒体、人人都是产品经理、雷峰网、199IT（数据报告） | 产品、运营、互联网从业者 |

行业预设 2026-11-02 在国内直连（不开代理）实测过：都带日期、近几天有更新。几个预设一起加时重复的信源自动合并。国内法律、医疗的专业网站（法院网、法制网、丁香园、医脉通）没有能用的 RSS，法律预设偏薄，**关键词要写全**（劳动合同、离婚、继承、合同纠纷……）。

不写 `--preset` 时用「学术动态,中文新闻」。**关键词决定候选对不对口**，本人常看的期刊和 arXiv 分类可以再加。

## 论文检索（OpenAlex）

- 按「关键词」搜论文标题，只要期刊论文和综述，不要撤稿和未来日期的，一次最多 50 篇。
- 近几天不到 5 篇时自动放宽到 30、90、180 天，候选文件和命令输出里会写。
- 想让论文检索用另一组词（如只用英文术语），在这个信源里写 `"词": ["Tang poetry", "classical Chinese poetry"]`。
- 老配置补上它：`TR add openalex`。
- 查询时关键词会发给 OpenAlex。不用填邮箱和密钥；额度按网络算，用完了第二天恢复；临时限流时程序会等十几秒重试。

## 新闻只留命中的

综合新闻什么都有。信源里写 `"只留命中": true`，没命中关键词的就不列（要先填关键词）。这个写法只是筛选，不是搜索：看的只有这些 RSS 最新的几十条，所以小众方向可能一条都没有。

## 加本人领域的期刊

先问本人常看哪几本，然后 `add`（几个地址可以一次给）。不知道 RSS 地址的，直接给期刊首页（如 `https://www.nature.com/nmat`），程序会在网页里找；**不要猜 RSS 地址**，猜错了程序会报「地址写错了」。

| 出版社 | RSS 地址的样子 | 说明 |
|--------|--------------|------|
| Nature 系列 | `https://www.nature.com/<期刊缩写>.rss`，如 `nenergy.rss`（Nature Energy）、`nmat.rss`（Nature Materials）；学科：`https://www.nature.com/subjects/<学科>.rss` | 给期刊首页也能找到 |
| Science 系列 | `https://www.science.org/action/showFeed?type=etoc&feed=rss&jc=<science / sciadv / scirobotics>` | 周刊 |
| Cell 系列 | `https://www.cell.com/<期刊>/current.rss`，如 `joule`、`chem` | 月刊，程序会自动放宽天数 |
| Elsevier（ScienceDirect） | `https://rss.sciencedirect.com/publication/science/<ISSN 去掉横线>` | **没写日期**：第一次 fetch 全列，以后只列新出现的 |
| Wiley | `https://onlinelibrary.wiley.com/feed/<eISSN 去掉横线>/most-recent` | 如 Advanced Energy Materials 是 16146840 |
| Springer | `https://link.springer.com/search.rss?facet-journal-id=<期刊编号>` | 编号在期刊网址里；RSS 没写期刊名，加 `--name` |
| PNAS | `https://www.pnas.org/action/showFeed?type=etoc&feed=rss&jc=pnas` | |
| 牛津（OUP，如 National Science Review） | 期刊页面上的 RSS 图标 | 更新慢 |
| ACS | 程序读不了（HTTP 403） | 换别的期刊，或用 arXiv / ChemRxiv 相近方向 |

ISSN、eISSN 在期刊官网「About」页或搜索「期刊名 ISSN」能查到。

## arXiv 分类

`add "arxiv:分类"`，几个分类合在一起：`add "arxiv:cond-mat.mtrl-sci OR physics.app-ph"`。

| 方向 | 分类 |
|------|------|
| 材料 | cond-mat.mtrl-sci |
| 应用物理、器件 | physics.app-ph |
| 化学物理 | physics.chem-ph |
| 生物（定量） | q-bio.NC（神经）、q-bio.BM（生物分子）等 |
| 经济、金融 | econ.GN、q-fin.GN |
| 自然语言处理 / AI / 机器学习 | cs.CL / cs.AI / cs.LG |
| 计算机视觉 | cs.CV |
| 人机交互（AI 怎么改变人做事） | cs.HC |
| 计算机与社会（AI 伦理、教育） | cs.CY |

arXiv 默认拿最新 100 篇（信源.json 里「条数」最多改到 200）；热门分类（cs.LG、cs.CL）一天就超过 100 篇，只能看到最新的。

## 中文信源

| 信源 | 地址 | 说明 |
|------|------|------|
| 量子位 | `https://www.qbitai.com/feed` | AI热点 预设里有 |
| 36氪 | `https://www.36kr.com/feed` | 创投、商业 |
| 爱范儿 | `https://www.ifanr.com/feed` | 数码 |
| 少数派、IT之家 | 见 科技数码 预设 | |

科学网、机器之心、知乎、公众号、丁香园、医脉通、法院网等没有能用的 RSS，**不要自己写爬虫去抓**。

FT中文网、经济学人、BBC 中文在国内直连打不开，不要加。新华网的 RSS 没有日期，还混着几年前的旧闻；人民网的 RSS 停在 2025 年；Google 新闻在国内直连打不开；必应的 RSS 经常返回空的或不相关的结果。这几个都不要加。

## 关键词

- 8–20 个，和本人的方向、目标人群都相关：一半讲「领域」（钙钛矿、perovskite、solar cell），一半讲「人群关心的事」（读博、PhD、研究生、导师、科研工具）。
- **中英文都写**：英文信源只认英文，`读博` 命中不了 Nature 的文章，要写 `PhD`、`doctoral`、`graduate student`。
- 同一个意思写几种说法；英文按整词匹配、复数也算（`perovskite` 能命中 perovskites），`PhD` 不会误命中别的词。
- 不要写「AI」「研究」「science」这种几乎每条都有的，分数就拉不开了。
- 排除词写本人明确不碰的（融资、股价、八卦、某个品牌……）。

## 打分怎么算

| 项 | 分 |
|----|----|
| 关键词出现在标题 | 每个 3 分 |
| 关键词只出现在摘要 | 每个 1 分 |
| （关键词合计最多 12 分） | |
| 上了 AI 日报热点榜、是当天日报头条、好几家都报了 | 最多 5 分 |
| 1 天内 / 3 天内 | +2 / +1 |

分数只是排序参考：挑候选时按 IP 档案判断本人讲不讲得了、目标人群关不关心。
