# RPA销售流向追溯与政策匹配 Python实现

## 1. 功能范围

本项目实现两个RPA需求的核心数据处理逻辑：

1. 婧雯需求：从流向表出发，识别计算起点，逐层向上追溯销售链路，匹配特殊商业/特殊医院政策，输出补差价计算底表。
2. 春智需求：从学接表出发，匹配终端流向，支持当月不足向前月份追溯，逐层向上追溯到业务公司和一级商业，匹配商业销售政策，输出数据底表。

RPA适合负责登录系统、下载文件、上传结果；本代码负责Excel读取、清洗、匹配、计算、输出。

## 2. 输入文件

### 婧雯需求

```text
input/jingwen/流向表.xlsx
input/jingwen/计算起点表.xlsx
input/jingwen/政策备案.xlsx
```

### 春智需求

```text
input/chunzhi/学接表.xlsx
input/chunzhi/流向表.xlsx
input/chunzhi/商业销售政策.xlsx
```

## 3. 输出文件

### 婧雯需求

```text
output/婧雯_补差价计算底表.xlsx
```

包含Sheet：

- 补差价计算底表
- 流向抻直过程表
- FIFO拆分明细表
- 政策未匹配明细表
- 链路异常表
- 数据异常表
- 运行日志

### 春智需求

```text
output/春智_数据底表.xlsx
```

包含Sheet：

- 春智_数据底表
- 学接流向匹配明细
- 跨月匹配明细表
- 流向抻直过程表
- 政策未匹配明细表
- 链路异常表
- 数据异常表
- 运行日志

## 4. 运行方式

安装依赖：

```bash
pip install -r requirements.txt
```

运行婧雯需求：

```bash
python main.py jingwen \
  --flow input/jingwen/流向表.xlsx \
  --start input/jingwen/计算起点表.xlsx \
  --policy input/jingwen/政策备案.xlsx \
  --output output/婧雯_补差价计算底表.xlsx
```

运行春智需求：

```bash
python main.py chunzhi \
  --sfe input/chunzhi/学接表.xlsx \
  --flow input/chunzhi/流向表.xlsx \
  --commercial-policy input/chunzhi/商业销售政策.xlsx \
  --output output/春智_数据底表.xlsx
```

## 5. 需要根据客户真实表头调整的位置

所有字段映射都在 `config.json` 中配置。如果Excel字段名和当前配置不同，只需要改config，不需要改主代码。

重点字段包括：

- 流向表：经销商名称、标准客户名称、销售日期、销售年月、标准产品名称、标准品规名称、标准批号、标准数量
- 学接表：客户名称、月份、标准产品、标准规格、学术接受度指数
- 政策表：一级经销商、二级经销商、三级经销商、医院、产品、执行日期/补差期间、价格

## 6. 重要业务规则

1. 流向追溯规则：当前层级的上游查找条件是 `流向表.标准客户名称 = 当前经销商名称`。
2. 产品和规格必须一致。
3. 批号一致优先；批号不一致只作为人工复核候选。
4. 上游销售日期不能晚于下游销售日期。
5. 数量按FIFO逐笔占用，支持一对多拆分。
6. 春智需求当月流向不足时，向前月份追溯补足。
7. 商业销售政策按 `执行日期 <= 实际销售日期` 的最新有效政策匹配。
8. 特殊政策按 `补差开始日期 <= 销售日期 <= 补差结束日期` 匹配。
