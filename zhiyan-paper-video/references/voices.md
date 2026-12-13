# 音色一览（2026-11-05）

写法：`--voice 模型:音色`，例如 `--voice MiniMax/speech-2.6-turbo:female-yujie`。中文每分钟按约 250 字算，英文按约 150 词（约 900 字符）算。

## MiniMax 快速 MiniMax/speech-2.6-turbo（中文一分钟约 ¥0.05）/ 高清 MiniMax/speech-2.6-hd（约 ¥0.09）

两个模型音色相同，高清版更自然，快速版便宜一些。一段最多 3000 字。

| 音色 | 说明 |
|------|------|
| female-yujie | 御姐，女声，成熟（候选，快速） |
| male-qn-jingying | 精英青年，男声（候选，快速） |
| female-shaonv | 少女，女声，清亮（候选，快速） |
| male-qn-qingse | 青涩青年，男声（候选，快速） |
| presenter_male | 男主持人，稳重（候选，高清） |
| audiobook_female_1 | 有声书女声，讲述感强（候选，高清） |
| English_CalmWoman | 英文女声，平静（英文候选，快速） |
| English_Trustworth_Man | 英文男声，可信稳重（英文候选，快速） |
| English_Graceful_Lady | 英文女声，优雅偏慢（英文候选，高清） |
| English_expressive_narrator | 英文男声，讲述感强（英文候选，高清） |

## 英文视频

`read --lang en` 后 `voices` 列的就是英文候选。英文按字符计费，同样一分钟比中文贵：快速约 ¥0.18、高清约 ¥0.32。

- English_ 音色是母语口音，发海外平台（YouTube）建议用。
- 中文视频里夹英文术语，中文音色也能念；缩写念不对就写 `SEM => S E M`。

## 怎么选

- 论文讲解：female-yujie、male-qn-jingying、presenter_male 都稳；presenter_male 更像学术报告。
- 想要讲故事的感觉：audiobook_female_1。
- 同一个账号的视频尽量用同一个音色，观众会记住这个声音。
