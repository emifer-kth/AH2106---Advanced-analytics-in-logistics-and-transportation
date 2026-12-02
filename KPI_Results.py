
import pandas as pd
from pathlib import Path
import re
from openpyxl.utils.datetime import from_excel, WINDOWS_EPOCH



DATA_FILE = (Path.home() / "OneDrive - KTH" / "Startkriterier_GPD_20260101-20261130 (1).xlsx" )

OUTPUT_DIR = DATA_FILE.parent
MANUAL_FILE = OUTPUT_DIR / "manual_review.csv"

START_DATE = pd.Timestamp("2026-01-01")
END_DATE = pd.Timestamp("2026-12-01")

# Update after completing the final review.
CUTOFF_DATE = pd.Timestamp("2026-11-30")

# "all" = Avvikelse + Godkänd
# "avvikelse" = only records currently marked Avvikelse

KPI1_MODE = "all"

CONSULTANT_SOURCE = "SKI (Konsult)"
CONTRACTOR_SOURCE = "SKI (Entreprenör)"
APPROVED_STATUS = "Godkänd"

TARGET_KPI1 = "0 findings/month"
TARGET_KPI2 = ">=85%"
TARGET_KPI3 = "100%"
TARGET_KPI4 = "Not specified"



def answer_to_bool(value):

    if pd.isna(value) or str(value).strip() == "":
        return None

    value = str(value).strip().lower()

    if value in ["ja", "yes", "y", "true", "1"]:
        return True

    if value in ["nej", "no", "n", "false", "0"]:
        return False

    raise ValueError(
        f"Invalid manual answer: {value}. Use ja/nej."
    )


def parse_excel_date(value, epoch=WINDOWS_EPOCH):

    """
    Handle different Excel date formats, including:
    2026-01-15
    2026-01-15 00:00:00
    15/01/2026
    15.01.2026
    20260115
    Excel serial date numbers
    """

    if pd.isna(value) or str(value).strip() == "":
        return pd.NaT

    text = str(value).strip()

    try:

        # Excel serial date numbers
        if re.fullmatch(r"\d{5}(?:[.,]\d+)?", text):

            result = pd.Timestamp(
                from_excel(
                    float(text.replace(",", ".")),
                    epoch=epoch
                )
            )

        # Compact date format: YYYYMMDD
        elif re.fullmatch(r"\d{8}", text):

            result = pd.to_datetime(
                text,
                format="%Y%m%d",
                errors="coerce"
            )

        # Other date formats
        else:

            iso_format = bool(
                re.match(
                    r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}",
                    text
                )
            )

            result = pd.to_datetime(
                text,
                dayfirst=not iso_format,
                errors="coerce"
            )

        if pd.isna(result):
            return pd.NaT

        return result.normalize()

    except (ValueError, TypeError, OverflowError):
        return pd.NaT


def parse_date(value):

    if pd.isna(value) or str(value).strip() == "":
        return pd.NaT

    result = parse_excel_date(value)

    if pd.isna(result):
        raise ValueError(f"Invalid manual date: {value}")

    return result


def format_percentage(value):

    if pd.isna(value):
        return "Pending verification"

    return f"{value:.1f}%"


def format_kpi4(value):

    if pd.isna(value):
        return "N/A"

    return f"{value:.1f}%"


def print_table(title, table):

    print("\n" + "=" * 100)
    print(title)
    print("=" * 100)
    print(table.to_string(index=False))



# 3. LOAD GPD DATA FROM EXCEL


def load_data():

    if not DATA_FILE.exists():

        raise FileNotFoundError(
            f"Excel file not found:\n{DATA_FILE}"
        )

    # Read Excel workbook
    with pd.ExcelFile(
        DATA_FILE,
        engine="openpyxl"
    ) as workbook:

        excel_epoch = workbook.book.epoch

        df = pd.read_excel(
            workbook,
            sheet_name=0,
            dtype=str
        )

    # Clean column names
    df.columns = (
        df.columns
        .astype(str)
        .str.strip()
        .str.replace("\ufeff", "", regex=False)
    )

    # Remove completely empty rows
    df = df.dropna(how="all").copy()

    required_columns = [
        "Id",
        "Startat av",
        "Startdatum",
        "Avvikelsestatus"
    ]

    for column in required_columns:

        if column not in df.columns:

            raise ValueError(
                f"Missing Excel column: {column}\n"
                f"Available columns: {df.columns.tolist()}"
            )

    optional_columns = [
        "Starttid",
        "Slutdatum",
        "Sluttid",
        "Åtgärdstid",
        "Enhet",
        "SK status",
        "Regeltyp",
        "Kravrubrik",
        "Prioritet"
    ]

    for column in optional_columns:

        if column not in df.columns:
            df[column] = ""

    # Clean important text columns
    text_columns = [
        "Id",
        "Startat av",
        "Avvikelsestatus"
    ]

    for column in text_columns:

        df[column] = (
            df[column]
            .astype("string")
            .str.strip()
        )

    # Convert Excel dates
    df["record_date"] = pd.to_datetime(
        df["Startdatum"].map(
            lambda value: parse_excel_date(
                value,
                epoch=excel_epoch
            )
        )
    )

    # Identify invalid dates
    invalid_dates = df[
        df["record_date"].isna()
    ]

    if not invalid_dates.empty:

        print("\nINVALID STARTDATUM VALUES")
        print(
            invalid_dates[
                ["Id", "Startdatum"]
            ].to_string(index=False)
        )

        raise ValueError(
            f"{len(invalid_dates)} Startdatum values "
            "could not be read."
        )

    # Validate IDs
    if df["Id"].isna().any() or df["Id"].eq("").any():

        raise ValueError(
            "Missing GPD IDs."
        )

    if df["Id"].duplicated().any():

        duplicates = df[
            df["Id"].duplicated(keep=False)
        ]

        print("\nDUPLICATE GPD IDs")

        print(
            duplicates[
                ["Id", "Startdatum"]
            ].to_string(index=False)
        )

        raise ValueError(
            "Duplicate GPD IDs found."
        )

    # Filter January-November 2026
    df = df[
        (df["record_date"] >= START_DATE)
        &
        (df["record_date"] < END_DATE)
    ].copy()

    # Validate cutoff date
    if (df["record_date"] > CUTOFF_DATE).any():

        raise ValueError(
            "Some records are after the review cutoff date. "
            "Verify and update CUTOFF_DATE."
        )

    # Create monthly reporting variable
    df["month"] = (
        df["record_date"].dt.strftime("%Y-%m")
    )

    return df


# 4. FILTER CONSULTANT AND CONTRACTOR RECORDS


def filter_consultant_records(df):

    consultant = df[
        df["Startat av"] == CONSULTANT_SOURCE
    ].copy()

    consultant = consultant[
        consultant["Avvikelsestatus"].isin([
            "Avvikelse",
            "Godkänd"
        ])
    ].copy()

    return consultant


def filter_contractor_records(df):

    contractor = df[
        df["Startat av"] == CONTRACTOR_SOURCE
    ].copy()

    return contractor



# 5. CREATE MANUAL REVIEW FILE


def prepare_manual_review(consultant):

    review_columns = [
        "Id",
        "Startat av",
        "Startdatum",
        "Starttid",
        "Slutdatum",
        "Sluttid",
        "Åtgärdstid",
        "Enhet",
        "Avvikelsestatus",
        "SK status",
        "Regeltyp",
        "Kravrubrik",
        "Prioritet"
    ]

    manual_columns = [
        "actual_correction_date",
        "kpi2_corrected_by_month_end",
        "kpi3_deadline_elapsed",
        "kpi3_corrected_within_deadline",
        "approved_extended_deadline",
        "notes"
    ]

    review = consultant[review_columns].copy()

    for column in manual_columns:
        review[column] = ""

    # Preserve existing manual assessments
    if MANUAL_FILE.exists():

        old = pd.read_csv(
            MANUAL_FILE,
            sep=";",
            encoding="utf-8-sig",
            dtype=str
        ).fillna("")

        if "Id" not in old.columns:

            raise ValueError(
                "manual_review.csv is missing the Id column."
            )

        old["Id"] = old["Id"].str.strip()

        if old["Id"].duplicated().any():

            raise ValueError(
                "Duplicate IDs in manual_review.csv."
            )

        for column in manual_columns:

            if column not in old.columns:
                old[column] = ""

        old = old.set_index("Id")

        for column in manual_columns:

            review[column] = (
                review["Id"]
                .map(old[column])
                .fillna("")
            )

    review = review.sort_values([
        "Startdatum",
        "Id"
    ])

    # Swedish Excel-compatible CSV formatting
    review.to_csv(
        MANUAL_FILE,
        sep=";",
        index=False,
        encoding="utf-8-sig"
    )

    return review


# 6. PREPARE KPI2 AND KPI3 DATA


def prepare_kpi_data(consultant, review):

    manual_columns = [
        "Id",
        "actual_correction_date",
        "kpi2_corrected_by_month_end",
        "kpi3_deadline_elapsed",
        "kpi3_corrected_within_deadline",
        "approved_extended_deadline",
        "notes"
    ]

    data = consultant.merge(
        review[manual_columns],
        on="Id",
        how="left",
        validate="one_to_one"
    )

    kpi2_results = []
    kpi3_elapsed_results = []
    kpi3_ontime_results = []

    for _, row in data.iterrows():

        corrected_date = parse_date(
            row["actual_correction_date"]
        )

        kpi2_manual = answer_to_bool(
            row["kpi2_corrected_by_month_end"]
        )

        kpi3_elapsed = answer_to_bool(
            row["kpi3_deadline_elapsed"]
        )

        kpi3_ontime = answer_to_bool(
            row["kpi3_corrected_within_deadline"]
        )

        
        # KPI2: Correction by month-end
        

        if pd.notna(corrected_date):

            if corrected_date > CUTOFF_DATE:

                raise ValueError(
                    f"Correction date after cutoff: {row['Id']}"
                )

            if corrected_date < row["record_date"]:

                raise ValueError(
                    f"Correction date before registration: "
                    f"{row['Id']}"
                )

            corrected_same_month = (
                corrected_date.to_period("M")
                ==
                row["record_date"].to_period("M")
            )

            kpi2_result = bool(corrected_same_month)

            if (
                kpi2_manual is not None
                and kpi2_manual != kpi2_result
            ):

                raise ValueError(
                    f"Conflicting KPI2 information: {row['Id']}"
                )

        else:

            kpi2_result = kpi2_manual

       
        # KPI3: Contractual deadline verification
       

        if kpi3_elapsed is False and kpi3_ontime is not None:

            raise ValueError(
                f"Deadline not elapsed for GPD {row['Id']}. "
                "Leave kpi3_corrected_within_deadline blank."
            )

        if kpi3_elapsed is None and kpi3_ontime is not None:

            raise ValueError(
                f"Complete deadline status for GPD {row['Id']}."
            )

        kpi2_results.append(kpi2_result)
        kpi3_elapsed_results.append(kpi3_elapsed)
        kpi3_ontime_results.append(kpi3_ontime)

    # Preserve True, False and None as distinct values
    data["kpi2_result"] = pd.Series(
        kpi2_results,
        index=data.index,
        dtype=object
    )

    data["kpi3_elapsed_result"] = pd.Series(
        kpi3_elapsed_results,
        index=data.index,
        dtype=object
    )

    data["kpi3_ontime_result"] = pd.Series(
        kpi3_ontime_results,
        index=data.index,
        dtype=object
    )

    return data



# 7. CALCULATE ALL FOUR KPIs


def calculate_kpis(consultant, contractor):

   
    # KPI1: Independent Inspection Findings
    # Target: 0 findings/month
    

    total_findings = len(consultant)

    avvikelse_findings = int(
        consultant["Avvikelsestatus"]
        .eq("Avvikelse")
        .sum()
    )

    if KPI1_MODE == "all":

        kpi1 = total_findings

    elif KPI1_MODE == "avvikelse":

        kpi1 = avvikelse_findings

    else:

        raise ValueError(
            "KPI1_MODE must be 'all' or 'avvikelse'."
        )

 
    # KPI2: Monthly GPD Resolution Rate
    # Target: >=85%
  

    kpi2_corrected = sum(
        value is True
        for value in consultant["kpi2_result"]
    )

    kpi2_pending = sum(
        value is None
        for value in consultant["kpi2_result"]
    )

    period_open = any(
        pd.Period(
            month,
            freq="M"
        ).end_time.normalize() > CUTOFF_DATE
        for month in consultant["month"].unique()
    )

    if (
        total_findings > 0
        and kpi2_pending == 0
        and not period_open
    ):

        kpi2 = (
            kpi2_corrected / total_findings
        ) * 100

    else:

        kpi2 = None

  
    # KPI3: Contractual Deadline Compliance
    # Target: 100%


    eligible = sum(
        value is True
        for value in consultant["kpi3_elapsed_result"]
    )

    corrected_on_time = sum(
        elapsed is True and ontime is True

        for elapsed, ontime in zip(
            consultant["kpi3_elapsed_result"],
            consultant["kpi3_ontime_result"]
        )
    )

    kpi3_pending = sum(
        elapsed is None
        or (
            elapsed is True
            and ontime is None
        )

        for elapsed, ontime in zip(
            consultant["kpi3_elapsed_result"],
            consultant["kpi3_ontime_result"]
        )
    )

    if eligible > 0 and kpi3_pending == 0:

        kpi3 = (
            corrected_on_time / eligible
        ) * 100

    else:

        kpi3 = None

  
    # KPI4: Contractor Approved Deficiencies
    # Number of approved contractor deficiencies
    # divided by all contractor-reported records
    # multiplied by 100

    contractor_total = len(contractor)

    contractor_approved = int(
        contractor["Avvikelsestatus"]
        .eq(APPROVED_STATUS)
        .sum()
    )

    contractor_avvikelse = int(
        contractor["Avvikelsestatus"]
        .eq("Avvikelse")
        .sum()
    )

    contractor_missing = int(
        contractor["Avvikelsestatus"]
        .fillna("")
        .eq("")
        .sum()
    )

    contractor_other = (
        contractor_total
        - contractor_approved
        - contractor_avvikelse
        - contractor_missing
    )

    if contractor_total > 0:

        kpi4 = (
            contractor_approved / contractor_total
        ) * 100

    else:

        kpi4 = None


    # Return all KPI results

    return {
        "KPI1": kpi1,
        "KPI2": kpi2,
        "KPI3": kpi3,
        "KPI4": kpi4,

        "Total_Findings": total_findings,
        "Avvikelse_Findings": avvikelse_findings,

        "KPI2_Corrected": kpi2_corrected,
        "KPI2_Pending": kpi2_pending,

        "KPI3_Eligible": eligible,
        "KPI3_Corrected_On_Time": corrected_on_time,
        "KPI3_Pending": kpi3_pending,

        "Contractor_Total": contractor_total,
        "Contractor_Approved": contractor_approved,
        "Contractor_Avvikelse": contractor_avvikelse,
        "Contractor_Missing": contractor_missing,
        "Contractor_Other": contractor_other
    }



# 8. CREATE TERMINAL TABLES

def print_results(df, consultant, contractor):

   
    # TABLE 1: Reporting sources
   

    sources = [
        (
            "GPD",
            "Digital monitoring of routine road inspections"
        ),
        (
            "SKI (Entreprenör)",
            "Contractor-reported deficiencies"
        ),
        (
            "SKI (Konsult)",
            "Independent inspection records"
        ),
        (
            "Väders",
            "Weather-related records"
        )
    ]

    counts = df["Startat av"].value_counts()

    table1 = pd.DataFrame([
        {
            "Reporting source": name,
            "Purpose": purpose,
            "Number of records": int(counts.get(name, 0))
        }

        for name, purpose in sources
    ])

    other_count = (
        len(df)
        - table1["Number of records"].sum()
    )

    if other_count > 0:

        table1.loc[len(table1)] = [
            "Other",
            "Other source records",
            other_count
        ]

    table1.loc[len(table1)] = [
        "Total",
        "",
        len(df)
    ]


    # TABLE 2: Overall KPI results
    

    overall = calculate_kpis(
        consultant,
        contractor
    )

    table2 = pd.DataFrame({

        "Performance indicator": [
            "KPI1 - Independent Inspection Findings",
            "KPI2 - Monthly GPD Resolution Rate",
            "KPI3 - Contractual Deadline Compliance",
            "KPI4 - Contractor Approved Deficiencies"
        ],

        "Target": [
            TARGET_KPI1,
            TARGET_KPI2,
            TARGET_KPI3,
            TARGET_KPI4
        ],

        "Result": [
            f"{overall['KPI1']} findings",
            format_percentage(overall["KPI2"]),
            format_percentage(overall["KPI3"]),
            format_kpi4(overall["KPI4"])
        ]
    })

  
    # TABLE 3: Monthly KPI results
  

    monthly_rows = []

    months = pd.period_range(
        START_DATE,
        END_DATE - pd.Timedelta(days=1),
        freq="M"
    )

    for month in months:

        month_text = str(month)

        month_consultant = consultant[
            consultant["month"] == month_text
        ]

        month_contractor = contractor[
            contractor["month"] == month_text
        ]

        result = calculate_kpis(
            month_consultant,
            month_contractor
        )

        monthly_rows.append({

            "Month": month_text,

            "KPI1 (findings)": result["KPI1"],

            "KPI2 (%)": format_percentage(
                result["KPI2"]
            ),

            "KPI3 (%)": format_percentage(
                result["KPI3"]
            ),

            "KPI4 (%)": format_kpi4(
                result["KPI4"]
            )
        })

    table3 = pd.DataFrame(monthly_rows)

    
    # TABLE 4: Contractor approval breakdown
  

    contractor_rows = []

    for month in months:

        month_text = str(month)

        month_consultant = consultant[
            consultant["month"] == month_text
        ]

        month_contractor = contractor[
            contractor["month"] == month_text
        ]

        result = calculate_kpis(
            month_consultant,
            month_contractor
        )

        contractor_rows.append({

            "Month": month_text,

            "Total": result["Contractor_Total"],

            "Godkänd": result["Contractor_Approved"],

            "Avvikelse": result["Contractor_Avvikelse"],

            "Missing status": result["Contractor_Missing"],

            "Other": result["Contractor_Other"],

            "KPI4 (%)": format_kpi4(result["KPI4"])
        })

    contractor_rows.append({

        "Month": "Total",

        "Total": overall["Contractor_Total"],

        "Godkänd": overall["Contractor_Approved"],

        "Avvikelse": overall["Contractor_Avvikelse"],

        "Missing status": overall["Contractor_Missing"],

        "Other": overall["Contractor_Other"],

        "KPI4 (%)": format_kpi4(overall["KPI4"])
    })

    table4 = pd.DataFrame(contractor_rows)


    # DISPLAY ALL TABLES


    pd.set_option("display.max_colwidth", None)
    pd.set_option("display.max_columns", None)
    pd.set_option("display.width", 200)

    print_table(
        "TABLE 1 - REPORTING SOURCES",
        table1
    )

    print_table(
        "TABLE 2 - OVERALL KPI RESULTS",
        table2
    )

    print_table(
        "TABLE 3 - MONTHLY KPI RESULTS",
        table3
    )

    print_table(
        "TABLE 4 - CONTRACTOR APPROVAL BREAKDOWN",
        table4
    )

   
    # DATA VERIFICATION
    

    print("\n" + "=" * 100)
    print("DATA VERIFICATION")
    print("=" * 100)

    print(f"Review cutoff date: {CUTOFF_DATE.date()}")
    print(f"Total GPD records: {len(df)}")

    print("\nKPI1 - Independent Inspection Findings")
    print(f"Calculation mode: {KPI1_MODE}")
    print(
        f"Consultant deficiency records: "
        f"{overall['Total_Findings']}"
    )
    print(
        f"Current Avvikelse status: "
        f"{overall['Avvikelse_Findings']}"
    )

    print("\nKPI2 - Monthly GPD Resolution Rate")
    print(
        f"Corrected by month-end: "
        f"{overall['KPI2_Corrected']}"
    )
    print(
        f"Missing manual assessments: "
        f"{overall['KPI2_Pending']}"
    )

    print("\nKPI3 - Contractual Deadline Compliance")
    print(
        f"Eligible deficiencies: "
        f"{overall['KPI3_Eligible']}"
    )
    print(
        f"Corrected within deadline: "
        f"{overall['KPI3_Corrected_On_Time']}"
    )
    print(
        f"Missing manual assessments: "
        f"{overall['KPI3_Pending']}"
    )

    print("\nKPI4 - Contractor Approved Deficiencies")
    print(
        f"Total contractor records: "
        f"{overall['Contractor_Total']}"
    )
    print(
        f"Approved contractor records: "
        f"{overall['Contractor_Approved']}"
    )
    print(
        f"Contractor records with Avvikelse status: "
        f"{overall['Contractor_Avvikelse']}"
    )
    print(
        f"Missing approval statuses: "
        f"{overall['Contractor_Missing']}"
    )
    print(
        f"Other approval statuses: "
        f"{overall['Contractor_Other']}"
    )
    print(
        f"Contractor approval rate: "
        f"{format_kpi4(overall['KPI4'])}"
    )

    print("\n" + "=" * 100)
    print("NOTES")
    print("=" * 100)

    print(
        "KPI2 and KPI3 remain pending until the required "
        "manual verification is complete."
    )

    if CUTOFF_DATE < END_DATE - pd.Timedelta(days=1):

        print(
            "The final reporting month is incomplete. "
            "Current results should be treated as provisional."
        )

    if overall["Contractor_Missing"] > 0:

        print(
            "WARNING: Some contractor records have missing "
            "approval statuses. They remain in the KPI4 denominator."
        )

    print(
        "KPI4 is calculated automatically from Excel records."
    )

    print(
        "All KPI results are displayed directly in the terminal."
    )

    print(
        "No KPI result CSV files are created."
    )

    print(f"\nManual review file: {MANUAL_FILE}")



# 9. MAIN PROGRAM

def main():

    print("\n" + "=" * 100)
    print("PEAB HEBY - GPD PERFORMANCE EVALUATION")
    print("Study period: January-November 2026")
    print("=" * 100)

    # Load Excel data
    df = load_data()

    # Filter consultant records for KPI1-KPI3
    consultant = filter_consultant_records(df)

    # Filter contractor records for KPI4
    contractor = filter_contractor_records(df)

    # Prepare manual verification
    review = prepare_manual_review(consultant)

    # Apply verified information
    consultant = prepare_kpi_data(
        consultant,
        review
    )

    # Display all four KPI results
    print_results(
        df,
        consultant,
        contractor
    )


if __name__ == "__main__":
    main()
