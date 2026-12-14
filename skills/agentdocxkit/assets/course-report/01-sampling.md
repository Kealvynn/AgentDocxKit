# 离散采样

## 实验原理

采样间隔和采样频率分别使用 [@eq:interval] 和 [@eq:rate]。每个数学关系独立编号。

$$
\Delta t = \frac{T}{N}
$$

{: id="eq:interval" }

$$
f_s = \frac{1}{\Delta t}
$$

{: id="eq:rate" }

## 实验内容

### 对照条件

以 1 Hz 正弦信号为例，在左闭右开的区间 $[0,1)$ 秒内采样。两组采样时刻见 [@fig:samples]。蓝点表示 A 组的 10 个样本，橙圈标出 B 组保留的 5 个样本。

![正弦信号及两组采样时刻](sampling.png)

{: id="fig:samples", caption="两种采样间隔下的正弦信号样本", width_cm=10 }

| 条件 | 采样间隔 |
| --- | --- |
| A | 0.1 s |
| B | 0.2 s |

{: id="tab:settings", caption="对照条件" }
