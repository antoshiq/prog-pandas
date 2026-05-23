import pandas as pd
import functions as pf

def main():

    # open file
    file_path = 'medical_diagnostic_devices_10000.xlsx'

    try:
        df = pd.read_excel(file_path)
    except FileNotFoundError:
        exit(f"Файла {file_path} не существует")

    df = pf.date_normalize(df)
    df = pf.status_normalize(df)
    df = pf.invalid_calibration_date_normalize(df)

    # creating xlsx file
    with pd.ExcelWriter('medical_devices_report.xlsx') as writer:
        pf.get_active_warranty(df).to_excel(writer, sheet_name='Active_Warranty', index=False)
        pf.get_clinics_with_most_issues(df).to_excel(writer, sheet_name='Issues_by_Clinic', index=False)
        pf.get_needs_calibration_models(df).to_excel(writer, sheet_name='Calibration_Report', index=False)
        pf.create_pivot_table(df).to_excel(writer, sheet_name='Pivot_Summary')


if __name__ == "__main__" :
    main()