# 信号重建

## 实验原理

采样与重建的理论背景见 [@ref:shannon]。重建前按 [@eq:rate] 核对采样频率，再比较重建信号和参考信号。

## 实验内容

### 误差记录

在相同的时间点记录两条信号的幅值，核对偏差是否集中在快速变化区段。

# 附录

{: number=false, toc=false, page_break_before=true }

按 [@tab:settings] 设置采样间隔，运行 [@code:samples] 可复算两组样本。每个元组依次记录时间（秒）和幅值。对照第一章的[对照条件](01-sampling.md#对照条件)检查样本数。

~~~python
from math import pi, sin


def samples(n):
    return [(i / n, sin(2 * pi * i / n)) for i in range(n)]


a, b = samples(10), samples(5)
~~~

{: id="code:samples", caption="生成两组正弦信号样本" }
