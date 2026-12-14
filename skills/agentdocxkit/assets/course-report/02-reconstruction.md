# 信号重建

## 实验原理

信号采样与恢复的理论背景见 [@ref:shannon]。本实验采用相邻两点的线性插值。按 [@eq:rate] 换算，两组采样频率分别为 10 Hz 和 5 Hz。

## 实验内容

### 误差记录

在 0.1 秒处，A 组直接采得的幅值约为 0.5878。B 组在 0 秒和 0.2 秒的幅值分别为 0 和 0.9511，取平均得到 0.4755。用未舍入的数值相减，差约为 0.1123。此处曲线位于两端连线的上方，因此插值结果偏低。

# 附录

{: number=false, toc=false, page_break_before=true }

按 [@tab:settings] 设置采样间隔，运行 [@code:samples] 可复算误差。对照第一章的[对照条件](01-sampling.md#对照条件)检查取样范围。

~~~python
from math import pi, sin


def samples(n):
    return [sin(2 * pi * i / n) for i in range(n)]


a, b = samples(10), samples(5)
estimate = (b[0] + b[1]) / 2
print(f"{a[1] - estimate:.4f}")
~~~

{: id="code:samples", caption="复算 0.1 秒处的插值误差" }
