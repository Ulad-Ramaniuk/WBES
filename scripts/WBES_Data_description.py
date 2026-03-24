import openpyxl
import pandas as pd
import matplotlib.pyplot as plt
from collections import Counter
import os

XLSX_PATH = "data/raw/DataDetails.xlsx"

wb = openpyxl.load_workbook(XLSX_PATH, read_only=True)
print(wb.sheetnames)
ws = wb["www.enterprisesurveys.org"]

all_rows = list(ws.rows)

print(f"Total rows    : {len(all_rows)}")
print(f"Total columns : {len(all_rows[0])}")

#Print column names
headers = [cell.value for cell in all_rows[2]]

for i, name in enumerate(headers):
    if name:
        clean = str(name).replace("\n", " ").strip()
        print(f"  [{i:2d}] {clean}")

# ── STEP 3: Helper functions + parse rows ──────────────────────
def safe_int(value):
    try:
        return int(value)
    except (TypeError, ValueError):
        return 0

def safe_str(value):
    return str(value).strip() if value is not None else ""

records = []
for row in all_rows[3:]:
    vals = [cell.value for cell in row]
    if not vals[0]:
        continue
    records.append({
        "country"       : safe_str(vals[0]),
        "year"          : safe_int(vals[1]),
        "region"        : safe_str(vals[7]),
        "total"         : safe_int(vals[8]),
        "small"         : safe_int(vals[9]),
        "medium"        : safe_int(vals[10]),
        "large"         : safe_int(vals[11]),
        "manufacturing" : safe_int(vals[13]),
        "exporters"     : safe_int(vals[20]),
        "non_exporters" : safe_int(vals[21]),
        "panel_years"   : safe_str(vals[25]),
        "panel_details" : safe_str(vals[26]),
    })

print(f"Records parsed: {len(records)}")

# ── STEP 4: DataFrame ──────────────────────────────────────────
import pandas as pd
df = pd.DataFrame(records)
df = df[df["year"] > 0].copy()

# ── STEP 5: Descriptive stats ──────────────────────────────────
print(f"\nCountries        : {df['country'].nunique()}")
print(f"Year range       : {df['year'].min()} – {df['year'].max()}")

waves = df.groupby("country").size().value_counts().sort_index()
print("\nWave distribution:")
for n, count in waves.items():
    print(f"  {n} wave(s): {count} countries")

# ── STEP 5.5: Firms surveyed by wave count ─────────────────────
# Calculate the number of waves (survey years) per country
country_wave_counts = df.groupby("country").size()

# Filter for countries with > 1 wave and sum their "total" surveyed firms
countries_gt_1 = country_wave_counts[country_wave_counts > 1].index
firms_gt_1 = df[df["country"].isin(countries_gt_1)]["total"].sum()

# Filter for countries with > 2 waves and sum their "total" surveyed firms
countries_gt_2 = country_wave_counts[country_wave_counts > 2].index
firms_gt_2 = df[df["country"].isin(countries_gt_2)]["total"].sum()

# Filter for countries with > 3 waves and sum their "total" surveyed firms
countries_gt_3 = country_wave_counts[country_wave_counts > 3].index
firms_gt_3 = df[df["country"].isin(countries_gt_3)]["total"].sum()

# Filter for countries with > 4 waves and sum their "total" surveyed firms
countries_gt_4 = country_wave_counts[country_wave_counts > 4].index
firms_gt_4 = df[df["country"].isin(countries_gt_4)]["total"].sum()

# Filter for countries with > 5 waves and sum their "total" surveyed firms
countries_gt_5 = country_wave_counts[country_wave_counts > 5].index
firms_gt_5 = df[df["country"].isin(countries_gt_5)]["total"].sum()

#Filter for countries with > 6 waves and sum their "total" surveyed firms
countries_gt_6 = country_wave_counts[country_wave_counts > 6].index
firms_gt_6 = df[df["country"].isin(countries_gt_6)]["total"].sum() 

print("\nFirm Survey Estimations:")
print(f"  Firms in countries with > 1 wave : {firms_gt_1:,}")
print(f"  Firms in countries with > 2 waves: {firms_gt_2:,}")
print(f"  Firms in countries with > 3 waves: {firms_gt_3:,}")
print(f"  Firms in countries with > 4 waves: {firms_gt_4:,}")
print(f"  Firms in countries with > 5 waves: {firms_gt_5:,}")
print(f"  Firms in countries with > 6 waves: {firms_gt_6:,}")

# Calculate exporter totals for the same groups
exporters_gt_1 = df[df["country"].isin(countries_gt_1)]["exporters"].sum()
exporters_gt_2 = df[df["country"].isin(countries_gt_2)]["exporters"].sum()
exporters_gt_3 = df[df["country"].isin(countries_gt_3)]["exporters"].sum()
exporters_gt_4 = df[df["country"].isin(countries_gt_4)]["exporters"].sum()
exporters_gt_5 = df[df["country"].isin(countries_gt_5)]["exporters"].sum()
exporters_gt_6 = df[df["country"].isin(countries_gt_6)]["exporters"].sum()

print("\nExporter Estimations:")
print(f"  Exporters in countries with > 1 wave : {exporters_gt_1:,}")
print(f"  Exporters in countries with > 2 waves: {exporters_gt_2:,}")
print(f"  Exporters in countries with > 3 waves: {exporters_gt_3:,}")
print(f"  Exporters in countries with > 4 waves: {exporters_gt_4:,}")
print(f"  Exporters in countries with > 5 waves: {exporters_gt_5:,}")
print(f"  Exporters in countries with > 6 waves: {exporters_gt_6:,}")

# ── STEP 6: ECA filter ─────────────────────────────────────────
eca = df[df["region"] == "ECA"].copy()
eca_waves = eca.groupby("country").size().sort_values(ascending=False)
eligible = eca_waves[eca_waves >= 4]

print(f"\nECA countries    : {eca['country'].nunique()}")
print(f"ECA 4+ waves     : {len(eligible)}")

# ── STEP 7: Exporter share ─────────────────────────────────────
eca4 = eca[eca["country"].isin(eligible.index) & (eca["total"] > 0)].copy()
eca4["exporter_share"] = eca4["exporters"] / eca4["total"] * 100

pivot = eca4.pivot_table(index="country", columns="year",
                         values="exporter_share", aggfunc="mean")
print("\nExporter share (%) — ECA 4+ wave countries:")
print(pivot.round(1).to_string())

# ── STEP 8: Save CSVs ──────────────────────────────────────────
os.makedirs("data/processed", exist_ok=True)
df.to_csv("data/processed/all_surveys.csv", index=False)
eca.to_csv("data/processed/eca_surveys.csv", index=False)
print("\nSaved CSVs to data/processed/")

# ── STEP 9: Charts ─────────────────────────────────────────────
os.makedirs("charts", exist_ok=True)

# Chart 1 — wave frequency
fig, ax = plt.subplots(figsize=(8, 4))
ax.bar(waves.index.astype(str), waves.values, color="#2E5FA3", edgecolor="white")
for i, (x, y) in enumerate(zip(waves.index.astype(str), waves.values)):
    ax.text(i, y + 0.5, str(y), ha="center", fontsize=10, fontweight="bold", color="#2E5FA3")
ax.set_xlabel("Number of survey waves")
ax.set_ylabel("Number of countries")
ax.set_title("How many times was each country surveyed?")
ax.spines[["top","right"]].set_visible(False)
plt.tight_layout()
plt.savefig("charts/1_wave_frequency.png", dpi=150)
plt.close()

# Chart 2 — ECA coverage dot grid
eca_countries = eca_waves.index.tolist()
all_years_eca = sorted(eca["year"].unique())
fig, ax = plt.subplots(figsize=(12, max(6, len(eca_countries) * 0.4)))
for ci, country in enumerate(eca_countries):
    cy = set(eca[eca["country"] == country]["year"])
    color = "#2E5FA3" if eca_waves[country] >= 4 else "#BDC3C7"
    for yi, year in enumerate(all_years_eca):
        if year in cy:
            ax.scatter(yi, ci, s=70, color=color, linewidths=0)
ax.set_yticks(range(len(eca_countries)))
ax.set_yticklabels(eca_countries, fontsize=8)
ax.set_xticks(range(len(all_years_eca)))
ax.set_xticklabels(all_years_eca, rotation=45, fontsize=8)
ax.set_title("ECA survey coverage (blue = 4+ waves)")
ax.spines[["top","right"]].set_visible(False)
plt.tight_layout()
plt.savefig("charts/2_eca_coverage.png", dpi=150, bbox_inches="tight")
plt.close()

# Chart 3 — exporter share
fig, ax = plt.subplots(figsize=(10, 5))
colors = plt.cm.tab20.colors
for i, country in enumerate(sorted(eligible.index)):
    cd = eca4[eca4["country"] == country].sort_values("year")
    if len(cd) >= 2:
        ax.plot(cd["year"], cd["exporter_share"], marker="o", markersize=5,
                color=colors[i % 20], linewidth=1.5, alpha=0.8, label=country)
ax.set_xlabel("Survey year")
ax.set_ylabel("Exporters as % of surveyed firms")
ax.set_title("Exporter share — ECA 4+ wave countries")
ax.legend(fontsize=7, ncol=3)
ax.spines[["top","right"]].set_visible(False)
plt.tight_layout()
plt.savefig("charts/3_exporter_share.png", dpi=150)
plt.close()

print("Saved charts to charts/")
print("\nDONE")


# Chart 4 — Firms, Exporters, and Exporter Share (Combo Chart)
fig, ax1 = plt.subplots(figsize=(10, 6))

categories = ['> 1', '> 2', '> 3', '> 4', '> 5', '> 6']
totals = [firms_gt_1, firms_gt_2, firms_gt_3, firms_gt_4, firms_gt_5, firms_gt_6]
exporters = [exporters_gt_1, exporters_gt_2, exporters_gt_3, exporters_gt_4, exporters_gt_5, exporters_gt_6]

# Calculate the remainder for stacking
others = [t - e for t, e in zip(totals, exporters)]

# Calculate the Share of Exporters (%)
shares = [(e / t * 100) if t > 0 else 0 for e, t in zip(exporters, totals)]

# --- PRIMARY AXIS (Stacked Bars for Absolute Numbers) ---
bar_oth = ax1.bar(categories, others, label="Other Firms", color="#2E5FA3", edgecolor="white", width=0.7)
bar_exp = ax1.bar(categories, exporters, bottom=others, label="Exporters", color="#E67E22", edgecolor="white", width=0.7)

# Add TOTAL numbers on top of the bars
for i, total in enumerate(totals):
    ax1.text(i, total + (max(totals)*0.02), f"{int(total):,}", ha="center", fontsize=9, fontweight="bold", color="#333333")

# --- SECONDARY AXIS (Line for Percentage Share) ---
ax2 = ax1.twinx()
line_share = ax2.plot(categories, shares, color="#AE2727", marker="o", linewidth=3, markersize=8, label="Exporter Share (%)")

# Add Percentage labels to the line points
for i, share in enumerate(shares):
    # Place the text slightly above the marker
    ax2.text(i, share + (max(shares)*0.03), f"{share:.1f}%", ha="center", fontsize=10, fontweight="bold", color="#AE2727")

# --- FORMATTING ---
ax1.set_xlabel("Number of Survey Waves")
ax1.set_ylabel("Total Firms Surveyed", color="#2E5FA3")
ax2.set_ylabel("Share of Exporters (%)", color="#000000")
ax1.set_title("Total Firms, Exporters, and Exporter Share by Minimum Wave Count")

# Combine legends from both axes
lines_1, labels_1 = ax1.get_legend_handles_labels()
lines_2, labels_2 = ax2.get_legend_handles_labels()
# Place legend in the upper right, you might need to adjust 'loc' if it overlaps with the line
ax1.legend(lines_1 + lines_2, labels_1 + labels_2, loc="center right", bbox_to_anchor=(1.0, 0.5))

# Clean up spines and formatting
ax1.spines[["top"]].set_visible(False)
ax2.spines[["top"]].set_visible(False)
ax1.ticklabel_format(style='plain', axis='y')

# Give the secondary axis some headroom so the line labels don't get cut off
ax2.set_ylim(0, max(shares) * 1.2) 

plt.tight_layout()
plt.savefig("charts/4_firms_exporters_combo.png", dpi=150)
plt.close()



# ── STEP 10: Generate HTML Report ──────────────────────────────
html_content = """
<!DOCTYPE html>
<html>
<head>
    <title>WBES Data Analysis Report</title>
    <style>
        body { font-family: Arial, sans-serif; max-width: 900px; margin: 40px auto; color: #333; }
        h1 { color: #2E5FA3; text-align: center; }
        h2 { border-bottom: 2px solid #ecf0f1; padding-bottom: 10px; margin-top: 40px; }
        .chart-container { text-align: center; margin-bottom: 30px; }
        img { max-width: 100%; height: auto; border: 1px solid #ddd; border-radius: 8px; box-shadow: 0 4px 8px rgba(0,0,0,0.1); }
    </style>
</head>
<body>

    <h1>WBES Data Analysis Dashboard</h1>
    <p>A summary of survey waves, country coverage, and exporter shares.</p>

    <h2>1. How many times was each country surveyed?</h2>
    <div class="chart-container">
        <img src="charts/1_wave_frequency.png" alt="Wave Frequency">
    </div>

    <h2>2. ECA Survey Coverage</h2>
    <div class="chart-container">
        <img src="charts/2_eca_coverage.png" alt="ECA Coverage">
    </div>

    <h2>3. Exporter Share (ECA 4+ waves)</h2>
    <div class="chart-container">
        <img src="charts/3_exporter_share.png" alt="Exporter Share">
    </div>

    <h2>4. Firms, Exporters, and Share by Wave Count</h2>
    <div class="chart-container">
        <img src="charts/4_firms_exporters_combo.png" alt="Combo Chart">
    </div>

</body>
</html>
"""

# Save the HTML file in the same directory where your script is running
with open("report.html", "w") as file:
    file.write(html_content)

print("Generated report.html!")