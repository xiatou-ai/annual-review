# 年终汇报模板的设计与素材

二十四套 PPTX 的版式系统、视觉组件、原生矢量图示引擎（`visual_engine.py`）、文字示例与纯标准库填充脚本（`render.py`）均由本项目独立制作。每套模板含 16 种原生可编辑页面（基础述职、一页年报、柱状/折线/环形/横向排行数据图、流程图/三层架构图/三大抓手/四象限逻辑图及 AI 风格自适应自由绘图画布），兼容 Apple Keynote、Microsoft PowerPoint 与 WPS Office。所有人名、工作经历、来源标题与统计数据均为虚构示范。

- **A 刻度** — 瑞士网格纯排版；**B 上坡** — 运动摄影松绿杂志（AI 配图）；**C 折页** — 东方赤金折纸雕塑（AI 配图）；**D 极光** — 苹果暗夜流体光雕（AI 配图）；**E 远岫** — 宋韵青绿山水（AI 配图）；**F 静奢** — 建筑光影杂志衬线。
- **G 蓝图** — 战略咨询深海蓝白；**H 陶土** — 奶油微水泥建筑画册；**I 钛金** — 锻造黑曜钛金旗舰；**J 棱镜** — 瓷白微光玻璃态科技。
- **K 金融** — 华尔街投行深绿米金；**L 红绸** — 新中式宫墙赤金盛典；**M 极简** — 包豪斯黑白画廊；**N 海洋** — 云端蔚蓝薄荷；**O 赛博** — 暗夜终端翡翠绿；**P 星云** — 深空紫粉发布会；**Q 晶格** — BI 藏青琥珀大屏。
- **R 绯樱** — 巴黎奶杏玫瑰轻奢；**S 抹茶** — 日式侘寂淡雅抹茶；**T 丹宁** — 复古刊物学院丹宁；**U 熔岩** — 炭黑熔岩红先锋战报；**V 湖蓝** — 北欧冰雾松石；**W 鎏金** — 暖白象牙香槟鎏金；**X 晨曦** — 苹果暖阳橙紫光球。
- 除 B–E 使用 AI 图像生成工具制作主视觉外，其余各套背景画布与几何光影均由本项目程序化高精度渲染生成，无第三方版权素材。

文件未嵌入字体文件，优先调用 `PingFang SC`、`STZhongsong`（华文中宋）、`Helvetica Neue`、`Avenir Next`、`Georgia`；在 Windows 电脑打开时，无衬线中文会自动平滑回落至 `Microsoft YaHei`（微软雅黑），不影响版式结构与可编辑性。

以下公开项目用于前期版式研究，本包不分发这些仓库的源码、模板、截图或字体：

- [歸藏的瑞士风版式](https://github.com/op7418/guizang-ppt-skill/blob/main/references/layouts-swiss.md)启发了对照页、时间记录与数据页的分工。
- [澜书的 HTML 演示模板](https://github.com/cclank/lanshu-html-ppt-templates)启发了 A 款的非对称标题与大年份刻度排版。
- [billLiao 的 PPT 设计系统](https://github.com/billLiao/PPT-Design-Skill/blob/main/skills/ppt-design-skill/design-system.md)提供了中西文字体搭配和跨平台兼容思路。
- [sharonzhang98 的编辑式商务汇报](https://github.com/sharonzhang98/editorial-pptx-deck)启发了图文分区与可编辑的逐行对照。
