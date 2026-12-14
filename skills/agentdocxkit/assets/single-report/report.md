+++
title = "样本有效性核验"
subtitle = "演示数据"
+++

# 核验方法

本例用 100 条模拟记录演示核验流程。按 [@fig:flow] 处理输入，采用 [@tab:metrics] 的判定条件。计算见 [@eq:coverage]，字段定义见 [@ref:example]。

## 输入记录

![从输入到核验结果的处理流程](flow.png)

{: id="fig:flow", caption="核验流程。字段定义见 [@ref:example]。", width_cm=12 }

1. 按 `sample_id` 核对 **唯一性**。
   - 重复编号单独记录。
   - 缺失编号的记录保留原始行号。
2. 在有效记录中统计 `observed` 和 `expected` 均已填写的条数。

> 有效样本占比以全部输入为分母，字段完整率以有效记录为分母。

## 判定条件

| 类别 | 指标 | 合格条件 |
| --- | --- | ---: |
| 数据 | 有效样本占比 | ≥ 95% |
| | 字段完整率 | ≥ 98% |
| 输出 | 异常清单 | 可追溯至输入行 |

{: id="tab:metrics", caption="样本核验条件", widths_cm=[3, 5, 6], merge_first_column=true }

设总样本数为 $n$，有效样本数为 $n_{\mathrm{valid}}$，有效样本占比为

$$
c = \frac{n_{\mathrm{valid}}}{n}
$$

{: id="eq:coverage" }

## 复算与结论

按 [@code:rates] 复算，100 条输入中有 97 条有效，其中 96 条字段完整。

~~~python
total, valid, complete = 100, 97, 96
print(f"{valid / total:.1%}", f"{complete / valid:.1%}")
~~~

{: id="code:rates", caption="分别计算两个比例" }

按 [@eq:coverage] 得到的有效样本占比为 97.0%，字段完整率为 99.0%。两项均达到 [@tab:metrics] 中的阈值。仍需回到[输入记录](#输入记录)核对异常行，才能判断清单能否追溯。

::: references
- {#ref:example} 样本字段约定（仅演示引用格式，交付前换为真实来源）。
:::
