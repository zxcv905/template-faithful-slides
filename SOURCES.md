# 来源与复用说明

从作者自己上次提交的同题包保留接口、契约处理、输入检查和文本例子。当前版本自行编写任务模块和重开核验流程。上游资料仅用于阅读方法，无捆绑源码、网页、字体、模板或第三方样图。以下为研究时的固定版本，运行时使用宿主已有库。许可注记只用于指明本次阅读范围。

- [scanny/python-pptx](https://github.com/scanny/python-pptx/blob/278b47b1dedd5b46ee84c286e77cdfb0bf4594be/src/pptx/shapes/placeholder.py#L315-L342) · MIT。区别自动裁切与完整等比放置，按槽位边界检查四周。

- [scanny/python-pptx](https://github.com/scanny/python-pptx/blob/278b47b1dedd5b46ee84c286e77cdfb0bf4594be/src/pptx/chart/chart.py#L159-L167) · MIT。核对图表缓存与内嵌表格，使用现有库并独立实现底层比对。

- [JetBrains/skills](https://github.com/JetBrains/skills/blob/3f53782dec7b5424bf6e8efbb90a46ee26f31798/slides/SKILL.md#L19-L49) · Apache-2.0 per slides/SKILL.md metadata。整册导出、页外与重叠风险提示，回看真实渲染。
