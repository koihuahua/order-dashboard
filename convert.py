# convert.py
# 作用：把 Excel 转换成 Parquet，之后 Streamlit 只读 Parquet，速度快、占内存小

import os
import sys
import pandas as pd

# ========= 只需要改这里 =========
INPUT_FILE  = "订单数据.xlsx"      # 你的 Excel 文件名
OUTPUT_FILE = "订单数据.parquet"   # 转换后生成的文件名
# ================================

def main():
    # 1. 检查输入文件是否存在
    if not os.path.exists(INPUT_FILE):
        print(f"❌ 找不到文件：{INPUT_FILE}")
        print("请确认 convert.py 和 Excel 文件在同一个文件夹里，且文件名一致。")
        sys.exit(1)

    # 2. 读取 Excel（read_only 模式，避免大文件爆内存）
    print(f"📖 正在读取 {INPUT_FILE} ...")
    try:
        df = pd.read_excel(INPUT_FILE, engine="calamine")
    except Exception as e:
        print(f"❌ 读取 Excel 失败：{e}")
        sys.exit(1)

    print(f"✅ 读取成功：{len(df):,} 行，{df.shape[1]} 列")

    # 3. 写入 Parquet
    print(f"💾 正在写入 {OUTPUT_FILE} ...")
    try:
        df.to_parquet(OUTPUT_FILE, index=False, compression="snappy")
    except Exception as e:
        print(f"❌ 写入 Parquet 失败：{e}")
        sys.exit(1)

    # 4. 打印结果对比
    xlsx_mb = os.path.getsize(INPUT_FILE) / 1024 / 1024
    pq_mb   = os.path.getsize(OUTPUT_FILE) / 1024 / 1024
    print(f"🎉 完成！")
    print(f"   原 Excel：{xlsx_mb:.1f} MB")
    print(f"   Parquet ：{pq_mb:.1f} MB（体积约为原来的 {pq_mb/xlsx_mb*100:.0f}%）")

if __name__ == "__main__":
    main()