"""
Lấy mẫu ngẫu nhiên theo user_id từ 2019-Nov.csv bằng DuckDB.

- Chọn ngẫu nhiên một tập user_id, giữ TOÀN BỘ dòng của các user được chọn.
- Dừng khi tổng số dòng đạt ~TARGET_ROWS (cộng dồn số dòng theo thứ tự user đã xáo trộn).
- Không ghi đè file gốc: kết quả ghi ra file mới.
"""
import time
import duckdb

SRC = "2019-Nov.csv"
OUT_CSV = "2019-Nov_sample_500k_by_user.csv"
OUT_PARQUET = "2019-Nov_sample_500k_by_user.parquet"
TARGET_ROWS = 500_000
SEED = 42  # đổi seed để có mẫu khác; giữ nguyên để tái lập kết quả

t0 = time.time()
con = duckdb.connect()
con.execute("PRAGMA threads=8")

# 1) Số dòng theo từng user
con.execute(f"""
    CREATE TEMP TABLE user_counts AS
    SELECT user_id, COUNT(*) AS n
    FROM read_csv_auto('{SRC}', header=true)
    GROUP BY user_id
""")
total_users, total_rows = con.execute(
    "SELECT COUNT(*), SUM(n) FROM user_counts").fetchone()
print(f"Tổng: {total_rows:,} dòng, {total_users:,} user ({time.time()-t0:.0f}s)")

# 2) Xáo trộn user theo hash(user_id, seed), cộng dồn số dòng, lấy đến khi đủ TARGET_ROWS
con.execute(f"""
    CREATE TEMP TABLE chosen AS
    SELECT user_id FROM (
        SELECT user_id,
               SUM(n) OVER (ORDER BY hash(user_id, {SEED}), user_id
                            ROWS UNBOUNDED PRECEDING) AS cum_n
        FROM user_counts
    )
    WHERE cum_n <= {TARGET_ROWS}
""")

# 3) Lọc toàn bộ dòng của các user được chọn và ghi ra file mới
con.execute(f"""
    CREATE TEMP TABLE sample AS
    SELECT e.*
    FROM read_csv_auto('{SRC}', header=true) e
    SEMI JOIN chosen c USING (user_id)
""")
con.execute(f"COPY sample TO '{OUT_CSV}' (HEADER, DELIMITER ',')")
con.execute(f"COPY sample TO '{OUT_PARQUET}' (FORMAT PARQUET)")

# 4) Kiểm tra nhanh
rows, users = con.execute(
    "SELECT COUNT(*), COUNT(DISTINCT user_id) FROM sample").fetchone()
print(f"Mẫu: {rows:,} dòng, {users:,} user")
print(con.execute("""
    SELECT event_type, COUNT(*) AS n,
           ROUND(100.0 * COUNT(*) / SUM(COUNT(*)) OVER (), 2) AS pct
    FROM sample GROUP BY 1 ORDER BY n DESC
""").fetchdf())
print(f"Đã ghi: {OUT_CSV}, {OUT_PARQUET} ({time.time()-t0:.0f}s)")
