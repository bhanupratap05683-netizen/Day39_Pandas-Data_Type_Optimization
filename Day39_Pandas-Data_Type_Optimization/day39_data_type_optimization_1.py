# ============================================================
# DAY 39 — Data Type Optimization
# Topics: .astype(), pd.to_numeric(), pd.to_datetime(),
#         category dtype, memory_usage(), downcast
# ============================================================

import pandas as pd

FILE = "Day39_Practice_Sheet.xlsx"

# ─────────────────────────────────────────────
# SECTION 1: Load & Inspect Raw Data
# ─────────────────────────────────────────────

df = pd.read_excel(FILE, sheet_name="Raw_Transactions")

print("=" * 55)
print("BEFORE OPTIMIZATION")
print("=" * 55)

# df.info() shows dtypes + memory estimate
df.info()

# memory_usage(deep=True) gives EXACT byte-level memory per column
# deep=True is essential for object/string columns
mem_before = df.memory_usage(deep=True)
total_before = mem_before.sum()

print(f"\nTotal Memory BEFORE: {total_before / 1024:.2f} KB")
print(f"Total Memory BEFORE: {total_before / 1024 / 1024:.4f} MB")
print()

# See all column dtypes at a glance
print("Dtypes BEFORE:")
print(df.dtypes)
print()


# ─────────────────────────────────────────────
# SECTION 2: Convert Date Strings → datetime64
# ─────────────────────────────────────────────

# Problem:  "Date" column is dtype=object (plain string)
# Fix:      pd.to_datetime() parses the string into a proper datetime

# pd.to_datetime(column, errors='coerce')
# errors='coerce' → invalid strings become NaT (Not a Time) instead of crashing
df["Date"] = pd.to_datetime(df["Date"], errors="coerce")

print("Date column after conversion:", df["Date"].dtype)
# Now you can do:  df["Date"].dt.year  /  df["Date"].dt.month  etc.
print("Year extracted sample:", df["Date"].dt.year.head(3).tolist())
print()


# ─────────────────────────────────────────────
# SECTION 3: Convert String Numbers → Numeric
#            pd.to_numeric() + downcast
# ─────────────────────────────────────────────

# pd.to_numeric(column, errors='coerce', downcast=None)
#
# errors='coerce'   → bad values become NaN, no crash
# downcast='float'  → picks smallest float type: float32 instead of float64
# downcast='integer'→ picks smallest int type:  int16/int32 instead of int64
#
# Why downcast matters:
#   float64 = 8 bytes per value
#   float32 = 4 bytes per value  → 50% memory savings!
#   int64   = 8 bytes per value
#   int16   = 2 bytes per value  → 75% memory savings!

df["Amount"] = pd.to_numeric(df["Amount"], errors="coerce", downcast="float")
df["Unit_Price"] = pd.to_numeric(df["Unit_Price"], errors="coerce", downcast="float")
df["Discount_Pct"] = pd.to_numeric(df["Discount_Pct"], errors="coerce", downcast="float")

# Quantity is whole numbers → downcast='integer'
df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce", downcast="integer")

print("Numeric dtypes after conversion:")
print(df[["Amount", "Quantity", "Unit_Price", "Discount_Pct"]].dtypes)
print()


# ─────────────────────────────────────────────
# SECTION 4: Convert Repetitive Strings → Category
#            .astype("category")
# ─────────────────────────────────────────────

# Category dtype is ideal when:
#   unique_values / total_rows  < ~50%
#   i.e. column repeats values a LOT
#
# How it works internally:
#   Pandas stores a lookup table of unique values (codes)
#   Each row stores only a small integer code, NOT the full string
#
# Example:
#   "North","South","East","West","Central" = 5 strings
#   500 rows × "North" stored 100 times as string = 500 × ~10 bytes = ~5000 bytes
#   With category: 5 strings stored ONCE + 500 tiny integer codes = ~540 bytes
#   Savings: ~89%

cat_cols = ["Region", "Category", "Sub_Category", "Status"]

for col in cat_cols:
    n_unique = df[col].nunique()
    n_total  = len(df[col])
    ratio    = n_unique / n_total
    print(f"  {col:15s} → {n_unique:3d} unique / {n_total} total  ({ratio:.1%} cardinality)")
    df[col] = df[col].astype("category")

print()
print("Category dtypes after conversion:")
print(df[cat_cols].dtypes)
print()


# ─────────────────────────────────────────────
# SECTION 5: Before vs After Comparison
# ─────────────────────────────────────────────

mem_after = df.memory_usage(deep=True)
total_after = mem_after.sum()

print("=" * 55)
print("AFTER OPTIMIZATION")
print("=" * 55)

df.info()

print(f"\nTotal Memory AFTER:  {total_after / 1024:.2f} KB")
print(f"Total Memory AFTER:  {total_after / 1024 / 1024:.4f} MB")
print()

saved_kb  = (total_before - total_after) / 1024
saved_pct = (1 - total_after / total_before) * 100

print(f"Memory Saved:        {saved_kb:.2f} KB  ({saved_pct:.1f}% reduction)")

# Column-by-column breakdown
print("\nColumn-level breakdown (bytes):")
comparison = pd.DataFrame({
    "Before": mem_before,
    "After":  mem_after
})
comparison["Saved"] = comparison["Before"] - comparison["After"]
comparison["Saved_%"] = ((comparison["Saved"] / comparison["Before"]) * 100).round(1)
print(comparison.to_string())
print()


# ─────────────────────────────────────────────
# SECTION 6: Validate — Make Sure Data is Intact
# ─────────────────────────────────────────────

print("Validation:")
print(f"  Rows:             {len(df)}")
print(f"  Null dates:       {df['Date'].isna().sum()}")
print(f"  Null amounts:     {df['Amount'].isna().sum()}")
print(f"  Region categories:{df['Region'].cat.categories.tolist()}")
print(f"  Status categories:{df['Status'].cat.categories.tolist()}")
print()

# Category columns behave like normal string columns for filtering
print("Filter test (Status == Completed):")
completed = df[df["Status"] == "Completed"]
print(f"  Completed transactions: {len(completed)}")

# Numeric columns work for math
print(f"\n  Mean Amount: ₹{df['Amount'].mean():,.2f}")
print(f"  Total Amount: ₹{df['Amount'].sum():,.2f}")


# ─────────────────────────────────────────────
# SECTION 7: Export Optimized DataFrame
# ─────────────────────────────────────────────

# Note: pandas converts category back to string when writing Excel
# datetime is written as proper date values
# downcasted numerics are written as numbers correctly

with pd.ExcelWriter("Day39_Optimized_Output.xlsx", engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Optimized_Data", index=False)

    # Summary sheet
    summary = pd.DataFrame({
        "Column":    comparison.index,
        "Before_B":  comparison["Before"].values,
        "After_B":   comparison["After"].values,
        "Saved_B":   comparison["Saved"].values,
        "Saved_Pct": comparison["Saved_%"].values
    })
    summary.to_excel(writer, sheet_name="Memory_Summary", index=False)

print("\nOptimized file saved: Day39_Optimized_Output.xlsx")
print("Done.")
