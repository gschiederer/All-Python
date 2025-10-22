import xlwings as xw
from  YSutils import *
import pickle
#Reopening Removed Rows List
with open(r"P:\SHARED\gtygoff\P44 API Caller\list_RemovedRows", "rb") as f:  # read it back using the same name
    removed_rows = pickle.load(f)
err_VBA()
input_file = sys.argv[1]
wb = xw.Book(input_file)
sheet = wb.sheets[0] 
#If the Clean Data command has run then we have clearance to remove the rows
if sheet.range(2,29).value == "Yes":
    for r in sorted(removed_rows, reverse=True):
        sheet.range((r, 1), (r, 21)).api.Delete(Shift=-4162)
        sheet.range(2,29).value = "No"  #Flip remove rows to no to prevent remove rows command from accidentally running twice and deleting a clean row
        #This makes it to where you would have to run the clean data command again before removing any more rows