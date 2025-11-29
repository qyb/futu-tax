'''
sudo apt install python3-openpyxl

启动成本需要从一个 json 文件里读取
启动时间从命令行参数获取 20211231 之类

python3 tax-futu.py 2022-Futu-Trading.xlsx 20211231 init.json
 第一个参数富途的流水文件
 第二个参数去年年底日期
 第三个参数, 年初时持仓的各股票成本, 只需要总成本信息, 币种和数量从流水文件里获得
'''
import json, sys
import openpyxl

with open(sys.argv[3]) as fp:
    init = json.load(fp)
    init_keys = list(init.keys()).sort()

workbook = openpyxl.load_workbook(sys.argv[1])
assert workbook.sheetnames == ['账户信息', '证券-持仓总览', '证券-资金总览', '证券-交易流水', '证券-资产进出', '证券-资金进出']

sheet = workbook['证券-持仓总览']
assert sheet['B1'].value == '日期'
assert sheet['F1'].value == '代码名称'
assert sheet['H1'].value == '币种'
assert sheet['I1'].value == '数量/面值'

start = {}
for row in sheet.iter_rows(min_row=2):
    if row[1].value == sys.argv[2]:
        start[row[5].value] = [row[7].value, int(float(row[8].value))]  # 假定股数都是整数

start_keys = list(start.keys()).sort()
assert init_keys == start_keys

for k in start:
    start[k].append(init[k])
# 代码: [币种, 数量, 总成本]

############################################################################

Realized_Gain = {
    'USD': 0,
    'HKD': 0
}

sheet = workbook['证券-交易流水']
records = []
for row in sheet.iter_rows(min_row=2):
    records.append([row[0].value, row[4].value, row[6].value, row[8].value, int(float(row[9].value)), float(row[13].value)])
    # 时间, 代码, 方向, 币种, 数量, 变动金额

for record in sorted(records, key=lambda foo:foo[0]): # 富途的流水单并不完全是时间顺序的...困惑
    timestamp = record[0]
    code = record[1]
    currency = record[3]
    amount = record[4]
    changed = record[5]
    if record[2] == '买入开仓':
        if code not in start:
            start[code] = [currency, amount, -changed]
            action = '开仓'
        else:
            assert start[code][0] == currency
            start[code][1] = start[code][1] + amount
            start[code][2] = start[code][2] - changed
            action = '加仓'
        print(f'{timestamp} {action} {code} {amount}, 花费 {-changed} {currency}')
    elif record[2] == '卖出平仓':
        total_cost = (start[code][2] / start[code][1]) * amount
        realized_gain = changed - total_cost
        if amount == start[code][1]:
            action = '清仓'
            del start[code]
        else:
            action = '平仓'
            start[code][1] = start[code][1] - amount
            start[code][2] = start[code][2] - total_cost
        if realized_gain > 0:
            result = '盈利'
        else:
            result = '亏损'
        print(f'{timestamp} {action} {code}, {result} {realized_gain} {currency}')

        Realized_Gain[currency] += realized_gain

    elif record[2] == '卖出开仓':
        print(record)
    elif record[2] == '买入平仓':
        print(record)
    else:
        print(record)

print(start)
print(Realized_Gain)
