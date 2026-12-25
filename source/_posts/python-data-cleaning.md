---
title: Python 数据清洗实践记录
date: 2026-12-25 22:00:00
categories:
  - 数据实践
tags:
  - Python
  - 数据清洗
  - 劳动教育
---


本次实践用 Python（pandas）对 **96,399 行**上海餐饮原始 CSV 数据进行清洗，最终得到 **64,028 行、9 个字段**并导出 CSV 与 Excel。

<!-- more -->

<style>
@media (min-width: 768px) {
  .main-inner { width: 1040px !important; max-width: 100% !important; margin-left: auto !important; margin-right: auto !important; }
  .post-body { width: 100% !important; max-width: 100% !important; }
}
@media (max-width: 767px) {
  .main-inner { width: auto !important; max-width: 100% !important; margin-left: 0 !important; margin-right: 0 !important; padding-left: 14px !important; padding-right: 14px !important; box-sizing: border-box !important; }
  .post-body { width: auto !important; max-width: 100% !important; }
}
.table-scroll { width: 100%; overflow-x: auto; -webkit-overflow-scrolling: touch; margin: 12px auto 20px; }
.post-body table.sample-table { font-size: 12px; line-height: 1.35; border-collapse: collapse; margin: 0 auto; }
.post-body table.sample-table th, .post-body table.sample-table td { padding: 4px 6px !important; white-space: nowrap !important; border: 1px solid #e2e8f0; text-align: center; }
.post-body table.sample-table th { background: #eef3f1; font-weight: 600; color: #1f3d34; }
.post-body table.sample-table td { background: #ffffff; color: #333333; }
</style>

## 一、数据清洗主要步骤

本次清洗严格按照课程任务的六个阶段执行，并逐阶段记录剩余行数，保证过程可追溯、结果可复现。

1. **任务 1：数据读取与初步探查。** 用 `pd.read_csv()` 读取原始 CSV 并创建数据副本，原始数据共 **96,399 行、11 列**，字段包括类别、行政区、点评数、口味、环境、服务、人均消费、城市、Lng、Lat 和评级。
2. **任务 2：无效字段与格式处理。** 用 `dropna(axis=1, how="all")` 删除全空列（本数据中的“评级”列全部为空），并删除取值恒为“上海市”的常量列“城市”；对“行政区”字段执行 `strip()` 去除前后空格（原数据中如“ 浦东新区”带前导空格）。处理后仍为 **96,399 行**，字段变为 9 个。
3. **任务 3：重复数据处理。** 先用 `drop_duplicates()` 删除所有字段完全相同的重复行，剩余 **77,685 行**；再按非空字段个数对记录按信息完整程度从高到低排序，以 `subset=["类别", "行政区", "Lng", "Lat"]`、`keep="first"` 做业务去重，优先保留信息更完整的记录，剩余 **64,154 行**。
4. **任务 4：缺失值与伪缺失值处理。** 删除“类别”或“行政区”缺失的记录后剩余 **64,037 行**；将口味、环境、服务中的 0 视为伪缺失值，用 `replace(0, np.nan)` 替换为空值，再分别用对应字段的中位数填充（本数据集填充值分别为 **7.2、7.1、7.1**），填充不改变行数。
5. **任务 5：异常值处理。** 过滤经纬度超出上海范围（Lng 120.85～122.12，Lat 30.68～31.88）的错误坐标，剩余 **64,028 行**。
6. **任务 6：数据导出与统计。** 将结果同时导出为 `上海餐饮_清洗后.xlsx` 和 `上海餐饮_清洗后.csv`（CSV 采用 `utf-8-sig` 编码防止中文乱码），最终数据为 **64,028 行、9 个字段**，复核无空值、无重复行。

核心清洗代码如下（与提交的项目 `result.py` 一致）：

```python
import numpy as np
import pandas as pd

# 任务1：读取 CSV 并复制数据副本
df = pd.read_csv("上海餐饮数据.csv", encoding="utf-8-sig").copy()
print("原始行数:", len(df))                       # 96399

# 任务2：删除全空列（评级）与常量城市列，行政区 strip 去空格
df = df.dropna(axis=1, how="all")
if df["城市"].nunique(dropna=False) == 1:
    df = df.drop(columns=["城市"])
df["行政区"] = df["行政区"].map(lambda x: x.strip() if isinstance(x, str) else x)
print("字段格式处理后行数:", len(df))               # 96399

# 任务3：先删完全重复行，再按信息完整度排序后业务去重（keep="first"）
df = df.drop_duplicates()                        # 77685
df["_n"] = df.notna().sum(axis=1)
df = df.sort_values("_n", ascending=False, kind="mergesort").drop(columns=["_n"])
df = df.drop_duplicates(subset=["类别", "行政区", "Lng", "Lat"], keep="first")
print("业务去重后行数:", len(df))                 # 64154

# 任务4：删除类别/行政区缺失行；口味/环境/服务的 0 替换为 NaN 后用中位数填充
df = df.dropna(subset=["类别", "行政区"])
df = df[(df["类别"].astype(str).str.strip() != "") & (df["行政区"].astype(str).str.strip() != "")]
print("删除缺失后行数:", len(df))                 # 64037
for col in ["口味", "环境", "服务"]:
    df[col] = pd.to_numeric(df[col], errors="coerce")
    median_val = df[col].median()                # 口味 7.2、环境 7.1、服务 7.1
    df[col] = df[col].replace(0, np.nan).fillna(median_val).round(1)

# 任务5：经纬度异常值过滤（上海范围）
df["Lng"] = pd.to_numeric(df["Lng"], errors="coerce")
df["Lat"] = pd.to_numeric(df["Lat"], errors="coerce")
df = df[df["Lng"].between(120.85, 122.12) & df["Lat"].between(30.68, 31.88)]
print("经纬度过滤后行数:", len(df))               # 64028

# 任务6：导出清洗后的 Excel 与 CSV，输出最终总行数
df["点评数"] = df["点评数"].round().astype(int)
df["人均消费"] = df["人均消费"].round().astype(int)
df = df.reset_index(drop=True)
df.to_excel("上海餐饮_清洗后.xlsx", index=False)
df.to_csv("上海餐饮_清洗后.csv", index=False, encoding="utf-8-sig")
print("最终数据总行数:", len(df))                 # 64028
```

## 二、手工清洗与程序自动化清洗的对比

如果把这 96,399 行数据交给人工在 Excel 里逐条处理，光是找出 18,714 条完全重复记录、按业务字段再挑出重复项并比较哪条信息更全，就要花费数小时，而且人工排序和筛选很容易漏掉带前导空格的行政区、把“0 分”误当成真实差评或漏改。手工处理还难以做到标准统一：不同人处理的边界口径不一致，换一批数据又要重来一遍。

用 Python 脚本自动化处理则不同：去重、中位数填充、经纬度区间过滤等规则一旦写定，几秒钟就能跑完全部 6 个步骤，各阶段行数自动打印出来方便核对，换一批新数据也能直接复用。但自动化并不等于把判断全部交给程序：比如哪些 0 是伪缺失、哪些列属于常量列、经纬度合理边界定在哪里、业务去重按哪几个字段组合，都必须先由人结合数据含义和业务场景制定规则。程序负责把规则执行到底，人负责对规则本身的合理性把关。

## 三、个人思考（劳动价值体会）

这次清洗让我切身体会到，重复、标准化的劳动环节最适合交给工具。6 万多行数据的格式统一、去重和范围筛选，人工逐行核对既慢又容易疲劳出错，脚本却能以稳定一致的标准完成。但工具节省下来的时间并没有让人的劳动失去价值，反而把人的精力推向更需要经验和责任心的环节：理解字段含义、设计去重规则、解释中位数填充带来的变化，以及对最终数据质量负责。

作为软件技术专业的学生，我更加理解“工具赋能劳动”的含义。脚本和自动化工具不是替人偷懒，而是把人从机械重复里解放出来，去做需求分析、规则设计和结果核验这些更有创造性的工作。同时我也认识到，提交数据成果时必须保留原始数据、清洗脚本和核验记录，让别人能按同样步骤复现结果——这种可追溯、可检验的态度，本身就是劳动严谨性的体现。

## 四、清洗前数据样例（前 50 行）

下表为原始 CSV（`上海餐饮数据.csv`）未经处理的**前 50 行**（表头不计入行数，共 11 个原始字段，“评级”列原本即为全空）。可以直观看到“行政区”列带有前导空格、经纬度保留原始小数位等原始状态。

<div class="table-scroll"><table class="sample-table"><thead><tr><th>类别</th><th>行政区</th><th>点评数</th><th>口味</th><th>环境</th><th>服务</th><th>人均消费</th><th>城市</th><th>Lng</th><th>Lat</th><th>评级</th></tr></thead><tbody><tr><td>烧烤</td><td>&nbsp;浦东新区</td><td>176</td><td>8</td><td>8.6</td><td>7.9</td><td>124</td><td>上海市</td><td>121.9678597</td><td>30.88447665</td><td></td></tr><tr><td>美食</td><td>&nbsp;闵行区</td><td>2</td><td>6.1</td><td>6.5</td><td>6.3</td><td>0</td><td>上海市</td><td>121.9677809</td><td>30.88381825</td><td></td></tr><tr><td>粤菜</td><td>&nbsp;浦东新区</td><td>141</td><td>6.7</td><td>7.2</td><td>6.6</td><td>141</td><td>上海市</td><td>121.933142</td><td>30.89322409</td><td></td></tr><tr><td>海鲜</td><td>&nbsp;浦东新区</td><td>76</td><td>7.2</td><td>7.2</td><td>7.3</td><td>148</td><td>上海市</td><td>121.9260623</td><td>30.89986826</td><td></td></tr><tr><td>烧烤</td><td>&nbsp;浦东新区</td><td>600</td><td>7.2</td><td>7.6</td><td>7</td><td>143</td><td>上海市</td><td>121.9258774</td><td>30.90109977</td><td></td></tr><tr><td>本菜</td><td>&nbsp;嘉定区</td><td>69</td><td>8.2</td><td>8.9</td><td>8.4</td><td>66</td><td>上海市</td><td>121.925866</td><td>30.90638367</td><td></td></tr><tr><td>本菜</td><td>&nbsp;嘉定区</td><td>69</td><td>8.2</td><td>8.9</td><td>8.4</td><td>66</td><td>上海市</td><td>121.925866</td><td>30.90638367</td><td></td></tr><tr><td>浙菜</td><td>&nbsp;浦东新区</td><td>21</td><td>7</td><td>7</td><td>6.9</td><td>146</td><td>上海市</td><td>121.9235668</td><td>30.90046394</td><td></td></tr><tr><td>海鲜</td><td>&nbsp;浦东新区</td><td>46</td><td>6.1</td><td>6.2</td><td>6</td><td>77</td><td>上海市</td><td>121.9226238</td><td>30.89948559</td><td></td></tr><tr><td>烧烤</td><td>&nbsp;浦东新区</td><td>4</td><td>6.9</td><td>6.9</td><td>6.9</td><td>0</td><td>上海市</td><td>121.9225918</td><td>30.89900991</td><td></td></tr><tr><td>浙菜</td><td>&nbsp;浦东新区</td><td>54</td><td>7.1</td><td>7.1</td><td>7</td><td>50</td><td>上海市</td><td>121.9225027</td><td>30.90187732</td><td></td></tr><tr><td>快餐</td><td>&nbsp;浦东新区</td><td>50</td><td>6.8</td><td>7</td><td>6.9</td><td>31</td><td>上海市</td><td>121.9220313</td><td>30.89896156</td><td></td></tr><tr><td>西餐</td><td>&nbsp;浦东新区</td><td>1321</td><td>8.5</td><td>8.3</td><td>7.8</td><td>70</td><td>上海市</td><td>121.9218625</td><td>30.89883681</td><td></td></tr><tr><td>西餐</td><td>&nbsp;浦东新区</td><td>1321</td><td>8.5</td><td>8.3</td><td>7.8</td><td>70</td><td>上海市</td><td>121.9218625</td><td>30.89883681</td><td></td></tr><tr><td>西餐</td><td>&nbsp;浦东新区</td><td>636</td><td>7.6</td><td>9.1</td><td>8</td><td>68</td><td>上海市</td><td>121.921295</td><td>30.89840868</td><td></td></tr><tr><td>西餐</td><td>&nbsp;浦东新区</td><td>636</td><td>7.6</td><td>9.1</td><td>8</td><td>68</td><td>上海市</td><td>121.921295</td><td>30.89840868</td><td></td></tr><tr><td>西餐</td><td>&nbsp;浦东新区</td><td>4</td><td>7.1</td><td>7.1</td><td>7.1</td><td>0</td><td>上海市</td><td>121.921241</td><td>30.89865659</td><td></td></tr><tr><td>粤菜</td><td>&nbsp;浦东新区</td><td>1421</td><td>7.4</td><td>7.7</td><td>7.5</td><td>108</td><td>上海市</td><td>121.9211199</td><td>30.90117024</td><td></td></tr><tr><td>料理</td><td>&nbsp;浦东新区</td><td>251</td><td>7.7</td><td>7.4</td><td>7.8</td><td>83</td><td>上海市</td><td>121.9209531</td><td>30.90110145</td><td></td></tr><tr><td>海鲜</td><td>&nbsp;浦东新区</td><td>336</td><td>7.5</td><td>7.5</td><td>7.3</td><td>121</td><td>上海市</td><td>121.9207952</td><td>30.90122055</td><td></td></tr><tr><td>疆菜</td><td>&nbsp;浦东新区</td><td>1</td><td>6.9</td><td>6.9</td><td>6.9</td><td>0</td><td>上海市</td><td>121.9206714</td><td>30.90034319</td><td></td></tr><tr><td>北菜</td><td>&nbsp;浦东新区</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0</td><td>上海市</td><td>121.9205592</td><td>30.90399516</td><td></td></tr><tr><td>北菜</td><td>&nbsp;浦东新区</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0</td><td>上海市</td><td>121.9205592</td><td>30.90399516</td><td></td></tr><tr><td>浙菜</td><td>&nbsp;浦东新区</td><td>302</td><td>7.2</td><td>7</td><td>6.8</td><td>75</td><td>上海市</td><td>121.9204545</td><td>30.90105999</td><td></td></tr><tr><td>美食</td><td>&nbsp;浦东新区</td><td>1</td><td>7.2</td><td>6.8</td><td>6.8</td><td>0</td><td>上海市</td><td>121.9204545</td><td>30.90086311</td><td></td></tr><tr><td>快餐</td><td>&nbsp;浦东新区</td><td>10</td><td>7.5</td><td>7.5</td><td>7.6</td><td>0</td><td>上海市</td><td>121.9204375</td><td>30.90050434</td><td></td></tr><tr><td>浙菜</td><td>&nbsp;浦东新区</td><td>243</td><td>7.9</td><td>7.5</td><td>7.3</td><td>64</td><td>上海市</td><td>121.9203087</td><td>30.89958501</td><td></td></tr><tr><td>啡厅</td><td>&nbsp;浦东新区</td><td>121</td><td>6.6</td><td>6.9</td><td>6.6</td><td>55</td><td>上海市</td><td>121.9202718</td><td>30.89926423</td><td></td></tr><tr><td>快餐</td><td>&nbsp;浦东新区</td><td>41</td><td>6.5</td><td>6.5</td><td>6.5</td><td>28</td><td>上海市</td><td>121.9202159</td><td>30.89828986</td><td></td></tr><tr><td>料理</td><td>&nbsp;浦东新区</td><td>62</td><td>7.7</td><td>7.7</td><td>7.7</td><td>92</td><td>上海市</td><td>121.9202128</td><td>30.89952614</td><td></td></tr><tr><td>粤菜</td><td>&nbsp;浦东新区</td><td>115</td><td>6.2</td><td>6.3</td><td>6.4</td><td>77</td><td>上海市</td><td>121.9202088</td><td>30.89910439</td><td></td></tr><tr><td>火锅</td><td>&nbsp;浦东新区</td><td>259</td><td>6.8</td><td>6.9</td><td>6.8</td><td>92</td><td>上海市</td><td>121.9201878</td><td>30.89908143</td><td></td></tr><tr><td>湘菜</td><td>&nbsp;浦东新区</td><td>606</td><td>7.2</td><td>7.3</td><td>7.2</td><td>64</td><td>上海市</td><td>121.920108</td><td>30.89787322</td><td></td></tr><tr><td>浙菜</td><td>&nbsp;浦东新区</td><td>335</td><td>6.9</td><td>7.2</td><td>7.1</td><td>78</td><td>上海市</td><td>121.9197896</td><td>30.9052402</td><td></td></tr><tr><td>啡厅</td><td>&nbsp;浦东新区</td><td>13</td><td>7.5</td><td>7.5</td><td>7.5</td><td>0</td><td>上海市</td><td>121.9178506</td><td>30.88596736</td><td></td></tr><tr><td>本菜</td><td>&nbsp;浦东新区</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0</td><td>上海市</td><td>121.9176016</td><td>30.88743572</td><td></td></tr><tr><td>美食</td><td>&nbsp;浦东新区</td><td>4</td><td>7.4</td><td>7.2</td><td>7.4</td><td>0</td><td>上海市</td><td>121.9170283</td><td>30.88354151</td><td></td></tr><tr><td>海鲜</td><td>&nbsp;浦东新区</td><td>43</td><td>7.3</td><td>7.3</td><td>7.4</td><td>95</td><td>上海市</td><td>121.9166172</td><td>30.88732165</td><td></td></tr><tr><td>粤菜</td><td>&nbsp;浦东新区</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0</td><td>上海市</td><td>121.9166053</td><td>30.88634623</td><td></td></tr><tr><td>海鲜</td><td>&nbsp;浦东新区</td><td>9</td><td>7.4</td><td>7.6</td><td>7.6</td><td>0</td><td>上海市</td><td>121.9165933</td><td>30.88731568</td><td></td></tr><tr><td>快餐</td><td>&nbsp;浦东新区</td><td>6</td><td>7.7</td><td>7.4</td><td>7.7</td><td>0</td><td>上海市</td><td>121.9161286</td><td>30.88655751</td><td></td></tr><tr><td>疆菜</td><td>&nbsp;浦东新区</td><td>4</td><td>6</td><td>6</td><td>6</td><td>0</td><td>上海市</td><td>121.9161286</td><td>30.88655751</td><td></td></tr><tr><td>美食</td><td>&nbsp;浦东新区</td><td>19</td><td>7</td><td>6.9</td><td>7</td><td>52</td><td>上海市</td><td>121.9158999</td><td>30.88454487</td><td></td></tr><tr><td>川菜</td><td>&nbsp;浦东新区</td><td>8</td><td>7.2</td><td>7.2</td><td>7.3</td><td>0</td><td>上海市</td><td>121.9158867</td><td>30.88721432</td><td></td></tr><tr><td>火锅</td><td>&nbsp;浦东新区</td><td>483</td><td>8.4</td><td>8.3</td><td>8.4</td><td>94</td><td>上海市</td><td>121.9158867</td><td>30.88721432</td><td></td></tr><tr><td>火锅</td><td>&nbsp;浦东新区</td><td>9</td><td>7.4</td><td>7.1</td><td>7.1</td><td>0</td><td>上海市</td><td>121.9158867</td><td>30.88721432</td><td></td></tr><tr><td>助餐</td><td>&nbsp;浦东新区</td><td>60</td><td>7</td><td>7.7</td><td>7.6</td><td>282</td><td>上海市</td><td>121.9158867</td><td>30.88721432</td><td></td></tr><tr><td>烧烤</td><td>&nbsp;浦东新区</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0</td><td>上海市</td><td>121.9158867</td><td>30.88721432</td><td></td></tr><tr><td>美食</td><td>&nbsp;浦东新区</td><td>13</td><td>7.5</td><td>7.5</td><td>7.5</td><td>0</td><td>上海市</td><td>121.9158867</td><td>30.88721432</td><td></td></tr><tr><td>啡厅</td><td>&nbsp;浦东新区</td><td>166</td><td>7</td><td>7.6</td><td>6.9</td><td>81</td><td>上海市</td><td>121.9158867</td><td>30.88721432</td><td></td></tr></tbody></table></div>## 五、清洗后数据样例（前 50 行）

下表为本次 `result.py` 脚本实际生成的 `上海餐饮_清洗后.csv` 的**前 50 行**（表头不计入行数，共 9 个字段）。可见“城市”列与全空“评级”列已删除，行政区前导空格已清除，所有评分均大于 0。

<div class="table-scroll"><table class="sample-table"><thead><tr><th>类别</th><th>行政区</th><th>点评数</th><th>口味</th><th>环境</th><th>服务</th><th>人均消费</th><th>Lng</th><th>Lat</th></tr></thead><tbody><tr><td>烧烤</td><td>浦东新区</td><td>176</td><td>8.0</td><td>8.6</td><td>7.9</td><td>124</td><td>121.9678597</td><td>30.88447665</td></tr><tr><td>美食</td><td>闵行区</td><td>2</td><td>6.1</td><td>6.5</td><td>6.3</td><td>0</td><td>121.9677809</td><td>30.88381825</td></tr><tr><td>粤菜</td><td>浦东新区</td><td>141</td><td>6.7</td><td>7.2</td><td>6.6</td><td>141</td><td>121.933142</td><td>30.89322409</td></tr><tr><td>海鲜</td><td>浦东新区</td><td>76</td><td>7.2</td><td>7.2</td><td>7.3</td><td>148</td><td>121.9260623</td><td>30.89986826</td></tr><tr><td>烧烤</td><td>浦东新区</td><td>600</td><td>7.2</td><td>7.6</td><td>7.0</td><td>143</td><td>121.9258774</td><td>30.90109977</td></tr><tr><td>本菜</td><td>嘉定区</td><td>69</td><td>8.2</td><td>8.9</td><td>8.4</td><td>66</td><td>121.925866</td><td>30.90638367</td></tr><tr><td>浙菜</td><td>浦东新区</td><td>21</td><td>7.0</td><td>7.0</td><td>6.9</td><td>146</td><td>121.9235668</td><td>30.90046394</td></tr><tr><td>海鲜</td><td>浦东新区</td><td>46</td><td>6.1</td><td>6.2</td><td>6.0</td><td>77</td><td>121.9226238</td><td>30.89948559</td></tr><tr><td>烧烤</td><td>浦东新区</td><td>4</td><td>6.9</td><td>6.9</td><td>6.9</td><td>0</td><td>121.9225918</td><td>30.89900991</td></tr><tr><td>浙菜</td><td>浦东新区</td><td>54</td><td>7.1</td><td>7.1</td><td>7.0</td><td>50</td><td>121.9225027</td><td>30.90187732</td></tr><tr><td>快餐</td><td>浦东新区</td><td>50</td><td>6.8</td><td>7.0</td><td>6.9</td><td>31</td><td>121.9220313</td><td>30.89896156</td></tr><tr><td>西餐</td><td>浦东新区</td><td>1321</td><td>8.5</td><td>8.3</td><td>7.8</td><td>70</td><td>121.9218625</td><td>30.89883681</td></tr><tr><td>西餐</td><td>浦东新区</td><td>636</td><td>7.6</td><td>9.1</td><td>8.0</td><td>68</td><td>121.921295</td><td>30.89840868</td></tr><tr><td>西餐</td><td>浦东新区</td><td>4</td><td>7.1</td><td>7.1</td><td>7.1</td><td>0</td><td>121.921241</td><td>30.89865659</td></tr><tr><td>粤菜</td><td>浦东新区</td><td>1421</td><td>7.4</td><td>7.7</td><td>7.5</td><td>108</td><td>121.9211199</td><td>30.90117024</td></tr><tr><td>料理</td><td>浦东新区</td><td>251</td><td>7.7</td><td>7.4</td><td>7.8</td><td>83</td><td>121.9209531</td><td>30.90110145</td></tr><tr><td>海鲜</td><td>浦东新区</td><td>336</td><td>7.5</td><td>7.5</td><td>7.3</td><td>121</td><td>121.9207952</td><td>30.90122055</td></tr><tr><td>疆菜</td><td>浦东新区</td><td>1</td><td>6.9</td><td>6.9</td><td>6.9</td><td>0</td><td>121.9206714</td><td>30.90034319</td></tr><tr><td>北菜</td><td>浦东新区</td><td>0</td><td>7.2</td><td>7.1</td><td>7.1</td><td>0</td><td>121.9205592</td><td>30.90399516</td></tr><tr><td>浙菜</td><td>浦东新区</td><td>302</td><td>7.2</td><td>7.0</td><td>6.8</td><td>75</td><td>121.9204545</td><td>30.90105999</td></tr><tr><td>美食</td><td>浦东新区</td><td>1</td><td>7.2</td><td>6.8</td><td>6.8</td><td>0</td><td>121.9204545</td><td>30.90086311</td></tr><tr><td>快餐</td><td>浦东新区</td><td>10</td><td>7.5</td><td>7.5</td><td>7.6</td><td>0</td><td>121.9204375</td><td>30.90050434</td></tr><tr><td>浙菜</td><td>浦东新区</td><td>243</td><td>7.9</td><td>7.5</td><td>7.3</td><td>64</td><td>121.9203087</td><td>30.89958501</td></tr><tr><td>啡厅</td><td>浦东新区</td><td>121</td><td>6.6</td><td>6.9</td><td>6.6</td><td>55</td><td>121.9202718</td><td>30.89926423</td></tr><tr><td>快餐</td><td>浦东新区</td><td>41</td><td>6.5</td><td>6.5</td><td>6.5</td><td>28</td><td>121.9202159</td><td>30.89828986</td></tr><tr><td>料理</td><td>浦东新区</td><td>62</td><td>7.7</td><td>7.7</td><td>7.7</td><td>92</td><td>121.9202128</td><td>30.89952614</td></tr><tr><td>粤菜</td><td>浦东新区</td><td>115</td><td>6.2</td><td>6.3</td><td>6.4</td><td>77</td><td>121.9202088</td><td>30.89910439</td></tr><tr><td>火锅</td><td>浦东新区</td><td>259</td><td>6.8</td><td>6.9</td><td>6.8</td><td>92</td><td>121.9201878</td><td>30.89908143</td></tr><tr><td>湘菜</td><td>浦东新区</td><td>606</td><td>7.2</td><td>7.3</td><td>7.2</td><td>64</td><td>121.920108</td><td>30.89787322</td></tr><tr><td>浙菜</td><td>浦东新区</td><td>335</td><td>6.9</td><td>7.2</td><td>7.1</td><td>78</td><td>121.9197896</td><td>30.9052402</td></tr><tr><td>啡厅</td><td>浦东新区</td><td>13</td><td>7.5</td><td>7.5</td><td>7.5</td><td>0</td><td>121.9178506</td><td>30.88596736</td></tr><tr><td>本菜</td><td>浦东新区</td><td>0</td><td>7.2</td><td>7.1</td><td>7.1</td><td>0</td><td>121.9176016</td><td>30.88743572</td></tr><tr><td>美食</td><td>浦东新区</td><td>4</td><td>7.4</td><td>7.2</td><td>7.4</td><td>0</td><td>121.9170283</td><td>30.88354151</td></tr><tr><td>海鲜</td><td>浦东新区</td><td>43</td><td>7.3</td><td>7.3</td><td>7.4</td><td>95</td><td>121.9166172</td><td>30.88732165</td></tr><tr><td>粤菜</td><td>浦东新区</td><td>0</td><td>7.2</td><td>7.1</td><td>7.1</td><td>0</td><td>121.9166053</td><td>30.88634623</td></tr><tr><td>海鲜</td><td>浦东新区</td><td>9</td><td>7.4</td><td>7.6</td><td>7.6</td><td>0</td><td>121.9165933</td><td>30.88731568</td></tr><tr><td>快餐</td><td>浦东新区</td><td>6</td><td>7.7</td><td>7.4</td><td>7.7</td><td>0</td><td>121.9161286</td><td>30.88655751</td></tr><tr><td>疆菜</td><td>浦东新区</td><td>4</td><td>6.0</td><td>6.0</td><td>6.0</td><td>0</td><td>121.9161286</td><td>30.88655751</td></tr><tr><td>美食</td><td>浦东新区</td><td>19</td><td>7.0</td><td>6.9</td><td>7.0</td><td>52</td><td>121.9158999</td><td>30.88454487</td></tr><tr><td>川菜</td><td>浦东新区</td><td>8</td><td>7.2</td><td>7.2</td><td>7.3</td><td>0</td><td>121.9158867</td><td>30.88721432</td></tr><tr><td>火锅</td><td>浦东新区</td><td>483</td><td>8.4</td><td>8.3</td><td>8.4</td><td>94</td><td>121.9158867</td><td>30.88721432</td></tr><tr><td>助餐</td><td>浦东新区</td><td>60</td><td>7.0</td><td>7.7</td><td>7.6</td><td>282</td><td>121.9158867</td><td>30.88721432</td></tr><tr><td>烧烤</td><td>浦东新区</td><td>0</td><td>7.2</td><td>7.1</td><td>7.1</td><td>0</td><td>121.9158867</td><td>30.88721432</td></tr><tr><td>美食</td><td>浦东新区</td><td>13</td><td>7.5</td><td>7.5</td><td>7.5</td><td>0</td><td>121.9158867</td><td>30.88721432</td></tr><tr><td>啡厅</td><td>浦东新区</td><td>166</td><td>7.0</td><td>7.6</td><td>6.9</td><td>81</td><td>121.9158867</td><td>30.88721432</td></tr><tr><td>助餐</td><td>浦东新区</td><td>25</td><td>6.6</td><td>7.1</td><td>7.2</td><td>77</td><td>121.9157347</td><td>30.88749229</td></tr><tr><td>龙虾</td><td>浦东新区</td><td>0</td><td>7.2</td><td>7.1</td><td>7.1</td><td>0</td><td>121.9157347</td><td>30.88749229</td></tr><tr><td>北菜</td><td>浦东新区</td><td>3</td><td>7.2</td><td>7.0</td><td>7.2</td><td>0</td><td>121.9156478</td><td>30.88716355</td></tr><tr><td>料理</td><td>浦东新区</td><td>2</td><td>7.0</td><td>7.0</td><td>7.0</td><td>39</td><td>121.9156478</td><td>30.88716355</td></tr><tr><td>西餐</td><td>浦东新区</td><td>5</td><td>7.5</td><td>7.5</td><td>7.7</td><td>0</td><td>121.9156478</td><td>30.88716355</td></tr></tbody></table></div>