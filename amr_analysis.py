import pandas as pd
import glob
import os

# -----------------------------
# 1. Find all CARD-RGI files
# -----------------------------
files = sorted(glob.glob("cleaned_*_rgi_results.txt"))

if len(files) == 0:
    raise FileNotFoundError("No CARD-RGI files found in current directory.")

print(f"Found {len(files)} CARD-RGI files")

# -----------------------------
# 2. Helper: extract strain name
# -----------------------------
def get_strain_name(filename):
    return (
        os.path.basename(filename)
        .replace("cleaned_", "")
        .replace("_rgi_results.txt", "")
    )

# Containers for results
functional_profiles = []
antibiotic_profiles = []
mechanism_profiles = []
hgt_profiles = []

# -----------------------------
# 3. Parse each CARD-RGI file
# -----------------------------
for file in files:
    strain = get_strain_name(file)

    try:
        rgi = pd.read_csv(file, sep="\t", low_memory=False)
    except pd.errors.EmptyDataError:
        print(f"Warning: '{file}' is empty — skipping")
        continue
    except Exception as e:
        print(f"Warning: failed to read '{file}': {e} — skipping")
        continue

    # Keep STRICT hits only
    if "Cut_Off" not in rgi.columns:
        print(f"Warning: 'Cut_Off' column missing in '{file}' — skipping")
        continue

    strict_hits = rgi[rgi["Cut_Off"] == "Strict"]

    # -------------------------
    # A) Functional AMR profile
    # -------------------------
    # Select functional profile columns if they exist
    func_cols = [
        "ORF_ID",
        "Best_Hit_ARO",
        "ARO",
        "Drug Class",
        "Resistance Mechanism",
        "AMR Gene Family",
    ]

    missing_func_cols = [c for c in func_cols if c not in strict_hits.columns]
    if missing_func_cols:
        print(f"Warning: missing columns {missing_func_cols} in '{file}' — skipping functional profile for this file")
        func = pd.DataFrame(columns=func_cols + ["Strain"])
    else:
        func = strict_hits[func_cols].copy()

    func["Strain"] = strain
    functional_profiles.append(func)

    # -------------------------
    # B) Antibiotic-centric view
    # -------------------------
    # Antibiotic-centric view (if columns present)
    if all(c in strict_hits.columns for c in ("Antibiotic", "Drug Class")):
        abx = (
            strict_hits[["Antibiotic", "Drug Class"]]
            .value_counts()
            .reset_index(name="Count")
        )
    else:
        abx = pd.DataFrame(columns=["Antibiotic", "Drug Class", "Count", "Strain"])
    abx["Strain"] = strain
    antibiotic_profiles.append(abx)

    # -------------------------
    # C) Mechanism-centric view
    # -------------------------
    if "Resistance Mechanism" in strict_hits.columns:
        mech = (
            strict_hits["Resistance Mechanism"]
            .value_counts()
            .reset_index()
        )
        mech.columns = ["Resistance Mechanism", "Count"]
    else:
        mech = pd.DataFrame(columns=["Resistance Mechanism", "Count", "Strain"])
    mech["Strain"] = strain
    mechanism_profiles.append(mech)

    # -------------------------
    # D) HGT red flags
    # -------------------------
    hgt_cols = ["Best_Hit_ARO", "AMR Gene Family"]
    if any(c not in strict_hits.columns for c in hgt_cols):
        hgt = pd.DataFrame(columns=hgt_cols + ["Strain"])
    else:
        hgt = strict_hits[hgt_cols].copy()

    hgt["Strain"] = strain
    hgt_profiles.append(hgt)

# -----------------------------
# 4. Combine all strains (safe concat with empty fallbacks)
# -----------------------------
func_cols_all = [
    "ORF_ID",
    "Best_Hit_ARO",
    "ARO",
    "Drug Class",
    "Resistance Mechanism",
    "AMR Gene Family",
    "Strain",
]
abx_cols_all = ["Antibiotic", "Drug Class", "Count", "Strain"]
mech_cols_all = ["Resistance Mechanism", "Count", "Strain"]
hgt_cols_all = ["Best_Hit_ARO", "AMR Gene Family", "Strain"]

if functional_profiles:
    functional_df = pd.concat(functional_profiles, ignore_index=True)
else:
    functional_df = pd.DataFrame(columns=func_cols_all)

if antibiotic_profiles:
    antibiotic_df = pd.concat(antibiotic_profiles, ignore_index=True)
else:
    antibiotic_df = pd.DataFrame(columns=abx_cols_all)

if mechanism_profiles:
    mechanism_df = pd.concat(mechanism_profiles, ignore_index=True)
else:
    mechanism_df = pd.DataFrame(columns=mech_cols_all)

if hgt_profiles:
    hgt_df = pd.concat(hgt_profiles, ignore_index=True)
else:
    hgt_df = pd.DataFrame(columns=hgt_cols_all)

# -----------------------------
# 5. Export to Excel
# -----------------------------
output_file = "Enterococcus_AMR_133_Strains.xlsx"

# Try preferred Excel engines, otherwise fall back to CSV outputs
engine = None
try:
    import xlsxwriter  # type: ignore
    engine = "xlsxwriter"
except Exception:
    try:
        import openpyxl  # type: ignore
        engine = "openpyxl"
    except Exception:
        engine = None

if engine is not None:
    with pd.ExcelWriter(output_file, engine=engine) as writer:
        functional_df.to_excel(writer, sheet_name="Functional_AMR_Profile", index=False)
        antibiotic_df.to_excel(writer, sheet_name="Antibiotic_Resistance", index=False)
        mechanism_df.to_excel(writer, sheet_name="Resistance_Mechanisms", index=False)
        hgt_df.to_excel(writer, sheet_name="HGT_Red_Flags", index=False)

    print(f"AMR analysis complete. Results saved to: {output_file}")
else:
    # Fallback: export separate CSVs
    functional_df.to_csv("Functional_AMR_Profile.csv", index=False)
    antibiotic_df.to_csv("Antibiotic_Resistance.csv", index=False)
    mechanism_df.to_csv("Resistance_Mechanisms.csv", index=False)
    hgt_df.to_csv("HGT_Red_Flags.csv", index=False)

    print("AMR analysis complete. xlsx writer not available; results saved as CSV files.")
