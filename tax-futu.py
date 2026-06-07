'''
sudo apt install python3-openpyxl
需要 openpyxl 这个库来读取富途的流水文件

启动成本需要从一个 json 文件里读取
启动时间从命令行参数获取 20211231 之类

JSON 文件格式
{
    "LONG": {
        "BABA": cost, /* 开仓成本包括手续费, 一个正数 */
        ...
    },
    "SHORT": {
        "9626": openshort_gain, /* 开仓的收入, 减去了手续费, 一个正数 */
        ...
    }
}

python3 tax-futu.py 2022-Futu-Trading.xlsx 20211231 init.json
python3 tax-futu.py 2023-Futu-Trading.xlsx 20221230 2022.json
python3 tax-futu.py 2024-Futu-Trading.xlsx 20231229 2023.json
python3 tax-futu.py 2025-Futu-Trading.xlsx 20241231 2024.json
 第一个参数, 富途的流水文件
 第二个参数, 去年年底日期, 注意每年都不一样
 第三个参数, 年初时持仓的各股票多头成本/空头开仓收入, JSON 文件
'''
import json, sys, pprint
import openpyxl

with open(sys.argv[3]) as fp:
    init = json.load(fp)
    init_long = init["LONG"] # 暂没有以 SHORT 持仓隔年的例子
    init_long_keys = list(init_long.keys())
    init_long_keys.sort()

workbook = openpyxl.load_workbook(sys.argv[1])
assert workbook.sheetnames == ['账户信息', '证券-持仓总览', '证券-资金总览', '证券-交易流水', '证券-资产进出', '证券-资金进出']

sheet = workbook['证券-持仓总览']
assert sheet['B1'].value == '日期'
assert sheet['F1'].value == '代码名称'
assert sheet['H1'].value == '币种'
assert sheet['I1'].value == '数量/面值'

start = { "LONG": {}, "SHORT": {} } # LONG 持仓和 SHORT 持仓
LONG = start["LONG"]
SHORT = start["SHORT"]
for row in sheet.iter_rows(min_row=2):
    if row[1].value == sys.argv[2]:
        LONG[row[5].value] = [row[7].value, int(float(row[8].value))]  # 假定股数都是整数

start_long_keys = list(LONG.keys())
start_long_keys.sort()
assert init_long_keys == start_long_keys

for k in LONG:
    LONG[k].append(init_long[k])
# 代码: [币种, 数量, 总成本]

############################################################################

Realized_Gain = {
    'USD': 0,
    'HKD': 0
}

sheet = workbook['证券-交易流水']
records = []
for row in sheet.iter_rows(min_row=2):
    records.append([row[0].value, row[4].value, row[6].value, row[8].value, abs(int(float(row[9].value))), float(row[13].value)])
    # 时间, 代码, 方向, 币种, 数量, 变动金额

for record in sorted(records, key=lambda foo:foo[0]): # 富途的流水单并不完全是时间顺序的...困惑
    timestamp = record[0]
    code = record[1]
    currency = record[3]
    amount = record[4]
    changed = record[5]
    if record[2] == '买入开仓':
        if code not in LONG:
            LONG[code] = [currency, amount, -changed]
            action = '多头开仓'
        else:
            assert LONG[code][0] == currency
            LONG[code][1] = LONG[code][1] + amount
            LONG[code][2] = LONG[code][2] - changed
            action = '多头加仓'
        print(f'{timestamp} {action} {code} {amount}, 花费 {-changed} {currency}')
    elif record[2] == '卖出平仓':
        total_cost = (LONG[code][2] / LONG[code][1]) * amount
        realized_gain = changed - total_cost
        if amount == LONG[code][1]:
            action = '多头清仓'
            del LONG[code]
        else:
            action = '多头平仓'
            LONG[code][1] = LONG[code][1] - amount
            LONG[code][2] = LONG[code][2] - total_cost
        if realized_gain > 0:
            result = '盈利'
        else:
            result = '亏损'
        print(f'{timestamp} {action} {code}, {result} {realized_gain} {currency}')

        Realized_Gain[currency] += realized_gain

    elif record[2] == '卖出开仓':
        if code not in SHORT:
            SHORT[code] = [currency, amount, changed]
        else:
            assert SHORT[code][0] == currency
            SHORT[code][1] = SHORT[code][1] + amount
            SHORT[code][2] = SHORT[code][2] + changed
    elif record[2] == '买入平仓':
        openshort_gain = (SHORT[code][2] / SHORT[code][1]) * amount
        realized_gain = openshort_gain + changed
        if amount == SHORT[code][1]:
            action = '空头清仓'
            del SHORT[code]
        else:
            action = '空头平仓'
            SHORT[code][1] = SHORT[code][1] - amount
            SHORT[code][2] = SHORT[code][2] - openshort_gain
        if realized_gain > 0:
            result = '盈利'
        else:
            result = '亏损'
        print(f'{timestamp} {action} {code}, {result} {realized_gain} {currency}')

        Realized_Gain[currency] += realized_gain

    else:
        print(record)

print("年末持仓")
pprint.pprint(start)

print()
print("交易盈亏")
print(Realized_Gain)
