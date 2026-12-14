+++
title = "系统验证技术报告"
subtitle = "实验方法与验收"
+++

# 项目概述

这份示例演示如何记录输入、处理和输出，并用可复核的指标评估实验结果。流程见 [@fig:flow]，指标见 [@tab:metrics]，计算方法见 [@eq:coverage]。方法记录可参见 [@ref:example]。

## 系统结构

![系统验证流程](flow.png)

{: id="fig:flow", caption="系统验证流程。方法见 [@ref:example]。", width_cm=12 }

### 输入检查

对每条输入执行以下步骤。

1. 确认数据完整性。
   - 检查 **必要字段** 和编号。
   - 使用 `UTF-8` 保存文本数据。
2. 记录输入数量和错误数。

> 记录出现错误的样本，并保留原始编号，方便复核。

#### 记录字段

记录字段见 [@code:fields]。

```text
sample_id, observed, expected
```

{: id="code:fields", caption="样本记录字段" }

##### 编号规则

样本按采集顺序编号。详细格式见 [验收指标](#验收指标)。

## 验收指标

| 类别 | 指标 | 合格条件 |
| --- | --- | ---: |
| 数据 | 样本覆盖率 | ≥ 95% |
| | 字段完整率 | ≥ 98% |
| 输出 | 验证结论 | 已记录 |

{: id="tab:metrics", caption="验收指标对照", widths_cm=[3, 5, 6], merge_first_column=true }

设总样本数为 $n$，有效样本数为 $n_{\mathrm{valid}}$，覆盖率按下式计算。

$$
c = \frac{n_{\mathrm{valid}}}{n}
$$

{: id="eq:coverage" }

## 结果说明

一次测试共收到 100 个样本，其中 97 个样本有效。按 [@eq:coverage] 计算，覆盖率为 97%，达到 [@tab:metrics] 所示的合格条件。

::: references
- {#ref:example} 示例资料. 系统验证方法说明（演示用文献条目）.
:::
