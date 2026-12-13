"""参考文献格式的规则：样式名、各类文献必须有的项、示例。"""

STYLES = {"gb": "GB/T 7714-2015", "apa": "APA 第 7 版", "mla": "MLA 第 9 版"}
TAG = {"gb": "国标", "apa": "APA", "mla": "MLA"}
ALIAS = {"gb": "gb", "国标": "gb", "gbt7714": "gb", "gb/t7714": "gb", "7714": "gb", "gb7714": "gb",
         "gbt": "gb", "国家标准": "gb", "apa": "apa", "apa7": "apa", "apa第7版": "apa", "mla": "mla",
         "mla9": "mla", "mla第9版": "mla", "all": "all", "全部": "all", "三种": "all"}

MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October",
          "November", "December"]
MONTHS_MLA = ["Jan.", "Feb.", "Mar.", "Apr.", "May", "June", "July", "Aug.", "Sept.", "Oct.", "Nov.", "Dec."]

REF_HEAD = r"^(?:#+\s*)?(?:参考文献|参考资料|引用文献|主要参考文献|References?|Bibliography|Works Cited|Literature Cited)\s*[:：]?\s*$"
END_HEAD = r"^(?:#+\s|致\s*谢|附\s*录|Appendix|Acknowledg)"

ORDERS = ["中文在前", "英文在前", "混排"]

SAMPLE = [
    "［1］ 张伟，李娜，王强，赵敏．基于深度学习的图像识别研究［J］．计算机学报，2021，44（3）：512-525．",
    "[2] LECUN Y, BENGIO Y, HINTON G. Deep learning[J]. Nature, 2015, 521(7553): 436-444. DOI:10.1038/nature14539.",
    "[3] Kahneman, Daniel. Thinking, Fast and Slow. Farrar, Straus and Giroux, 2011.",
    "[5] 周志华. 机器学习[M]. 北京: 清华大学出版社, 2016.",
    "[6] 刘洋. 城市更新中的社区参与机制研究[D]. 同济大学, 2019.",
    "[7] 王小明. 乡村振兴背景下的农村电商发展. 农业经济问题, 2020(5): 88-96",
    "[8] LeCun, Y., Bengio, Y., & Hinton, G. (2015). Deep learning. Nature, 521(7553), 436–444. https:"
    "//doi.org/10.1038/nature14539",
    "[9] Hochreiter, S., & Schmidhuber, J. (1997). Long short-term memory. Neural Computation, 9(8), 1735–1780.",
    "[10] Smith, J. A. (2020). Writing a literature review (2nd ed.). Sage.",
    "[11] 国家统计局. 中华人民共和国2023年国民经济和社会发展统计公报[EB/OL]. (2024-02-29). https:"
    "//www.stats.gov.cn/sj/zxfb/202402/t20240228_1947915.html.",
    "[12] 陈静, 黄磊. 大学生睡眠质量与学业表现的关系[C]//中国心理学会. 第二十三届全国心理学学术会议摘要集. 2021: 112-113.",
]

SAMPLE_BIB = """@article{he2016deep,
  title   = {Deep Residual Learning for Image Recognition},
  author  = {He, Kaiming and Zhang, Xiangyu and Ren, Shaoqing and Sun, Jian},
  journal = {Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition},
  pages   = {770--778},
  year    = {2016}
}

@book{goodfellow2016,
  title     = {Deep Learning},
  author    = {Goodfellow, Ian and Bengio, Yoshua and Courville, Aaron},
  publisher = {MIT Press},
  address   = {Cambridge, MA},
  year      = {2016}
}

@phdthesis{li2018,
  title  = {面向社交网络的情感分析方法研究},
  author = {李明},
  school = {北京大学},
  year   = {2018}
}
"""
