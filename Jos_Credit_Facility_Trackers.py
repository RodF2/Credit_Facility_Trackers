import os
import win32com.client as win32
from datetime import datetime

def main():
    """Automates the process of combining Excel tabs and creating a draft email in Outlook."""
    # --- CONFIGURATION ---
    # The folder where the source Excel trackers are located.
    source_folder = r"C:\Users\rfarahmand\Box\Management Company\FinOps\Treasury\Credit Facilities"

    # The names of the source files.
    tracker_1_name = "JPM Mgmt Sub Revolver - Compliance and Interest Tracker.xlsx"
    tracker_2_name = "FRB GP Services Revolver - Compliance and Interest Tracker.xlsx"

    # The names of the tabs to copy.
    tab_1_name = "Daily Calculation"
    tab_2_name = "GP Daily"

    # --- SCRIPT START ---
    print("Starting Excel and Outlook automation...")
    excel = None
    
    try:
        # 1. Open a new, separate instance of Excel to avoid interfering with other open files.
        excel = win32.DispatchEx('Excel.Application')
        excel.ScreenUpdating = False
        excel.DisplayAlerts = False
        excel.Visible = False # Keep Excel hidden in the background

        # 2. Open the source workbooks
        print(f"Opening {tracker_1_name}...")
        wb1_path = os.path.join(source_folder, tracker_1_name)
        wb1 = excel.Workbooks.Open(wb1_path)

        print(f"Opening {tracker_2_name}...")
        wb2_path = os.path.join(source_folder, tracker_2_name)
        wb2 = excel.Workbooks.Open(wb2_path)

        # 3. Create a new workbook and copy the tabs
        print("Creating new workbook and copying tabs...")
        new_workbook = excel.Workbooks.Add()

        # Copy first tab
        wb1.Sheets(tab_1_name).Copy(Before=new_workbook.Sheets(1))
        
        # Copy second tab
        wb2.Sheets(tab_2_name).Copy(Before=new_workbook.Sheets(1))

        # The new workbook now has 3 sheets: the two copied ones, and the default 'Sheet1'.
        # We will delete the default sheet.
        new_workbook.Sheets("Sheet1").Delete()

        # 4. Copy and paste all sheets as values
        print("Converting all sheets to values...")
        for sheet in new_workbook.Sheets:
            used_range = sheet.UsedRange
            used_range.Copy()
            used_range.PasteSpecial(Paste=-4163) # -4163 corresponds to xlPasteValues
            excel.Application.CutCopyMode = False # Clear the clipboard

        # 5. Rename the 'Daily Calculation' tab
        print("Renaming tab...")
        new_workbook.Sheets(tab_1_name).Name = "MgmtCo Daily"

        # Save the new workbook to a temporary location
        temp_folder = os.environ.get('TEMP', 'C:\Temp')
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        temp_filename = f"Revolver_Schedules_{timestamp}.xlsx"
        temp_filepath = os.path.join(temp_folder, temp_filename)
        new_workbook.SaveAs(temp_filepath)
        print(f"New workbook saved temporarily to: {temp_filepath}")

        # 6. Create the Outlook email
        print("Creating Outlook email...")
        outlook = win32.Dispatch('outlook.application')
        mail = outlook.CreateItem(0) # 0 represents a MailItem

        mail.To = "jchafik@sixthstreet.com"
        mail.CC = "DKang@sixthstreet.com"
        mail.Subject = "GP and MgmtCo Revolver Schedule"
        mail.HTMLBody = "Hi Joseph,<br><br>Please see the attached updated schedules.<br><br>"
        mail.Attachments.Add(temp_filepath)

        # Display the email for review before sending
        mail.Display(True)
        print("Email draft has been created and is displayed for your review.")

    except Exception as e:
        print(f"An error occurred: {e}")
        import traceback
        traceback.print_exc()

    finally:
        # 7. Clean up the Excel process
        if excel:
            print("Cleaning up Excel processes...")
            excel.ScreenUpdating = True
            excel.DisplayAlerts = True
            # Use a try/except block for each close operation to ensure all run
            try:
                if 'wb1' in locals() and wb1: wb1.Close(SaveChanges=False)
            except Exception:
                pass
            try:
                if 'wb2' in locals() and wb2: wb2.Close(SaveChanges=False)
            except Exception:
                pass
            try:
                # The new workbook is saved, so we don't need to save changes.
                if 'new_workbook' in locals() and new_workbook: new_workbook.Close(SaveChanges=False)
            except Exception:
                pass
            excel.Quit()
            # Release the COM object
            excel = None
        print("Script finished.")

if __name__ == "__main__":
    main()
