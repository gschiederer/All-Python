import xlwings as xw
import pandas as pd
from datetime import date
import numpy as np
from  YSutils import *
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.styles import PatternFill
import tempfile
import os
from xlwings import XlwingsError
import pickle
def CleanData(file):
    #Pandas sheet
    test = pd.read_excel(file)
    #xlwings sheet
    wb = xw.Book(file)
    sheet = wb.sheets[0] 
    #Has all the columns
    columns = list(test.columns)
    #Turns the column into an index using a dictionary so that I can change a cell in excel wings
    column_dict = {col: i+1 for i, col in enumerate(columns)}

    #for integer validation
    def is_int(value):
        try:
            int(value)
            return True
        except (ValueError, TypeError):
            return False
        
    #Checks if the cell has an error, is blank, or if it has a space or empty string in it
    def is_cell_useful(val):
        if pd.isna(val):            
            return False
        if isinstance(val, str):
            if val.strip() == '':   
                return False  
        return True

    def parse_date_cell(val):
        try:
            pd.to_datetime(val, errors='raise')
        except Exception:
            if isinstance(val, str):
                try:
                    return pd.to_datetime(val.strip(), errors='raise')
                except Exception:
                    return False
            else:
                return False
        else:
            return True
        
    bad_rows = []
    removed_rows = []
    removed_dims = []

    #Removing/Changing non_useful cells
    for c,i in enumerate(columns):   #starts at 0, iterates through column names
        if c<9:      #Up to pickup date
            for k,cell in enumerate(test[i]):   #for values in FakePro, Ozip, Dzip etc. Starts at 0. Values in excel start at 2
                if is_cell_useful(cell)==False:  #If cell is blank, throws an error, has an empty string or a space
                    print(1)
                    if c==4 or c==5 or c==6:  #If column is length width or height
                                  #add two to align with excel rows
                        removed_dims.append(k+2)
                        continue             #Continue so that it doesn't execute any other code
                    else:
                        bad_rows.append([k+2, columns[c],"Blank or error cell"])
                        removed_rows.append(k+2)
                        continue
                elif c==4 or c==5 or c==6:
                    if isinstance(cell,np.floating):
                        test[i][k] = int(cell)
                        sheet.range((k+2,c+1)).value = test[i][k]
                    elif type(cell) == str:
                        try:
                            int(cell.strip())      #For case where input = "48 " or "48"
                        except Exception as e:
                            #If that doesn't work assume it's bad data and throw it in bad dims
                            removed_dims.append(k+2)
                        else:
                            sheet.range((k+2,c+1)).value = int(cell.strip()) #If it doesn't throw an error then change that value. 
                         
        #If accesorial columns have anything other than 1's or 0s I'll assume they're 0       
        elif c<21:
            for k,j in enumerate(test[i]):
                if j != 1 and j!= 0:
                    sheet.range((k+2,c+1)).value = 0
        else:
            break
                    
    #Removing rows with multiple empty dims so proportion of bad dim rows aren't greater than workbook
    removed_dims = list(set(removed_dims))
    #Less than 25 percent we replace those dims with 48\
    
    if len(removed_dims)/len(test)<=.25 and len(removed_dims)/len(test)>.10:
        for c in range(4, 7):
            for k,j in enumerate(test[columns[c]]):
                if is_cell_useful(j)==False or type(j) == str:
                    sheet.range((k+2,c+1)).value = 48
    #Less than 10 percent we extend the list of bad rows with all the rows with bad dims
    elif len(removed_dims)/len(test)<=.10:
        removed_rows.extend(removed_dims)
        for c in range(4, 7):
            for k,j in enumerate(test[columns[c]]):
                if is_cell_useful(j)==False or type(j) == str:
                    bad_rows.append([k+2,columns[c],"Bad Dims"])
    #If it's greater than 25 percent we need to get better dims
    else:
        print("Go back to customer to get new dims")
        sys.exit(1)
        
    #Fake Pro Validation
    for i in range(2, len(test[columns[0]])+2):   #Start from row 2(first value) and go to end. Columns[0] will return "Fake pro or Pro Number"
        currItem = test[columns[0]].iloc[i-2]
        try:
            #Will correct case where "10000001"
            currItem = int(test[columns[0]].iloc[i-2]) #Setting the current item which is pulled with the first value at index 0 so row - 2
        except Exception as e:
            badCharList = []  #List of bad characters if it's a string
            if type(currItem)  == str:
                for char in currItem:
                    if char.isdigit() == False:
                        badCharList.append(char)  #if the character is not an integer add to list
                for bc in badCharList:
                    currItem = currItem.replace(bc, "")  #Go through an replace each of those characters with nothing
                if len(currItem)!=9:     #If iots all text or 1f5l this will catch those and reject them
                    bad_rows.append([i,columns[0],"Bad Pro Number"])
                    removed_rows.append(i)
                    continue
                else:
                    currItem = int(currItem)        #If there was a case like 10000000@1 it would replace the @ and convert it to an int
                    sheet.range((i,1)).value = currItem   #Replace the value in xlwings
                    continue
                    
            else: 
                bad_rows.append([i,columns[0],"Wrong data type"])
                removed_rows.append(i)
                continue
        else:
            #Changes text value to int
            sheet.range((i,1)).value = currItem
        #Reject any fake pro that does not have 9 digits
        length = len(str(currItem))
        if length!=9:
            bad_rows.append([i,columns[0],"Bad Pro Number"])
            removed_rows.append(i)
    
    removed_zips = []    
    #Ozip/Dzip Validation
    for i in range(2, len(test[columns[1]])+2):
        #Made a list so I can just iterate through ozip and dzip since proces wil be the same
        currList = []
        currList.append(test[columns[1]].iloc[i-2])
        currList.append(test[columns[2]].iloc[i-2])
        #Turn every zip into a str just in case they weren't already and take out leading spaces
        cell = sheet.range((i, 2))
        cell.number_format = "@"
        cell.value = str(currList[0]).strip()
        cell1 = sheet.range((i, 3))
        cell1.number_format = "@"
        cell1.value = str(currList[1]).strip()
        currList[0] = str(currList[0]).strip()
        currList[1] = str(currList[1]).strip()
        #Taking out any spaces in canadian zips
        for c,curr in enumerate(currList):  #c=0, c=1
            if curr != curr.replace(" ", ''):
                sheet.range((i,c+2)).value = curr.replace(" ", '').upper()
                curr = curr.replace(" ", '').upper()
                currList[c] = curr
            if curr != curr.replace("-", ''):
                sheet.range((i,c+2)).value = curr.replace("-", '').upper()
                curr = curr.replace("-", '').upper()
                currList[c] = curr

              
            #Making sure there is leading 0s   
            if len(curr)<5:
                if curr.isdigit()==True:
                    for l in range(0, 5-len(curr)):
                        sheet.range((i,c+2)).value = "0" + curr
                        curr = "0" + curr
                        currList[c] = curr
                    continue
                else:
                    removed_zips.append(i)
                    bad_rows.append([i,columns[c+1],"Bad zip"])
                    continue
            
            #Cleaned and salvaged any zips possible now need to remove zips like 76f89 or N558KL
            #If US zip
            if len(curr)==5:
                if curr.isdigit()==False:
                    removed_zips.append(i)
                    bad_rows.append([i, columns[c+1],"Bad zip"])
                    continue
            #If canadian zip
            if len(curr)==6:
                sheet.range((i,c+2)).value = curr.upper()   #convert to upper case letters
                curr = curr.upper()
                chk = False
                if is_int(curr[0]) == False:
                    if is_int(curr[1]) == True:
                        if is_int(curr[2]) == False:
                            if is_int(curr[3]) == True:
                                if is_int(curr[4]) == False:
                                    if is_int(curr[5]) == True:
                                        chk = True
                if chk == False:
                    removed_zips.append(i)
                    bad_rows.append([i,columns[c+1],"Bad zip"])
                    continue
            if len(curr)>6:
                removed_zips.append(i)
                bad_rows.append([i,columns[c+1],"Bad zip"])
    removed_zips = list(set(removed_zips))
    if len(removed_zips)/len(test)<=.20:
        removed_rows.extend(removed_zips)
    #If it's greater than 20 percent we need to get better zips
    else:
        print("Too many zips outside of expected range they should use truckload or parcel carrier")
        sys.exit(1)
                                
    #Weight Cleaning
    removed_weight = []
    for i in range(2, len(test[columns[3]])+2):
        currItem = test[columns[3]].iloc[i-2]
        if isinstance(currItem, np.integer) == False:
            try:
                #Will correct case where "10000001"
                currItem = int(test[columns[3]].iloc[i-2]) #Setting the current item which is pulled with the first value at index 0 so row - 2
            except Exception as e:
                badCharList = []  #List of bad characters if it's a string
                if type(currItem)  == str:
                    for char in currItem:
                        if char.isdigit() == False:
                            badCharList.append(char)  #if the character is not an integer add to list
                    for bc in badCharList:
                        currItem = currItem.replace(bc, "")  #Go through an replace each of those characters with nothing
                    if len(currItem)<2:     #If iots all text or 1f5l this will catch those and reject them
                        removed_weight.append(i)
                        bad_rows.append([i,columns[3],"Bad weight"])
                        continue
                    else:
                        currItem = int(currItem)        #If there was a case like 10000000@1 it would replace the @ and convert it to an int
                        sheet.range((i,4)).value = currItem   #Replace the value in xlwings
                        
                else: 
                    removed_weight.append(i)
                    bad_rows.append([i,columns[3],"Bad weight"])
                    continue
            else:
                #Changes text value to int
                sheet.range((i,4)).value = currItem
        if currItem>15000 or currItem<50:
            removed_weight.append(i)
            bad_rows.append([i,columns[3],"Bad weight"])
                
    if len(removed_weight)/len(test)<=.20:
        removed_rows.extend(removed_weight)
    #If it's greater than 25 percent we need to get better weights
    else:
        print("Too many weights outside of expected range they should use truckload or parcel carrier")
        sys.exit(1)

    class_set = {50,55,60,65,70,77,5,85,92.5,100,110,125,150,175,200,250,300,400,500}

    #Class Validation
    removed_class = []
    for i in range(2, len(test[columns[7]])+2):
        currItem = test[columns[7]].iloc[i-2]
        try:
            currItem = int(test[columns[7]].iloc[i-2]) #Setting the current item which is pulled with the first value at index 0 so row - 2
        except Exception as e:
            badCharList = []
            if type(currItem)  == str:
                for char in currItem:
                    if char.isdigit() == False and char != '.':  #Extra case where there is 92.#5 or something like that. Doesn't exclude the .
                        badCharList.append(char)
                for bc in badCharList:
                    currItem = currItem.replace(bc, "")
                if len(currItem)<2:    #If class is less than two characters we know it's bad
                    bad_rows.append([i,columns[7],"invalid class"])
                    removed_class.append(i)
                    continue
                else:
                    currItem = int(currItem)
                    sheet.range((i,8)).value = currItem
                    
            else: 
                bad_rows.append([i,columns[7],"Wrong data type"])
                removed_class.append(i)
                continue
        
        #Correcting rounding issues
        if currItem == 93 or currItem == 92:
            sheet.range((i,8)).value = 92.5
            currItem = 92.5
        if currItem == 77 or currItem == 78:
            sheet.range((i,8)).value = 77.5
            currItem = 77.5
        
        #Not a valid class
        if currItem not in class_set:
            bad_rows.append([i,columns[7],"Invalid class"])
            removed_class.append(i)

    #Proportion of bad classes
    if len(removed_class)/len(test)<=.20:
        removed_rows.extend(removed_class)
    #If it's greater than 20 percent we need to get better weights
    else:
        print("Too many classes outside of expected range")
        sys.exit()
    removed_dates = []    
    for i in range(2, len(test[columns[8]])+2):
        currItem = test[columns[8]].iloc[i-2]
        '''Result will be a converted date it it's a string or has an extra space, 
        True if already a date, or false if not a valid date'''
        result = parse_date_cell(currItem)
        if result == False:
            removed_dates.append(i)
            bad_rows.append([i,columns[8],"Bad date"])
            continue
        elif result == True:
            pass
        else:
            sheet.range((i,9)).value = result
            currItem = result
        #Throws out date if it's greater than 7 days from now or before today
        today = pd.Timestamp(date.today())
        if today > currItem or today + pd.Timedelta(days=7)<currItem:
            removed_dates.append(i)
            bad_rows.append([i,columns[8],"Bad date"])
            
    if len(removed_dates)/len(test)<=.20:
        removed_rows.extend(removed_dates)
    else:
        print("You need to get different dates these aren't valid")
        sys.exit(1)
    '''If a combined greater than 50 percent of the data was bad
    (very unlikely that it wasn't caught already), tell the user to get new data''' 
    removed_rows = sorted(list(set(removed_rows)))  #remove all duplicates and sort from smallest to largest(should be already but just in case)
    
    if len(removed_rows)/len(test)>.5:  #Check to see if all the data removed is greater than 50%
        print("Over 50 percent of the data was lost try to get different data")
        sys.exit(1)
    #HIGHLIGHTING THE BAD COLUMNS IN REMOVED ROWS
    problem_columns = []  
    bad_rows.sort(key=lambda x: x[0])    #sort the bad_rows by the row which is in the first place of the list
   
    for i in bad_rows:       #I want to find all the unique columns where there is a problem
        if i[1] not in problem_columns:
            problem_columns.append(i[1])
    
    count_dict = {}
    for c,j in enumerate(removed_rows):  #I want to create a dictionary inside of a dictionary for each bad row which contains the bad columns for that particular row
        count_dict[j]={}  # If row 2 was an issue it would make a new dictionary with key '2'
        for n, i in enumerate(columns):  #for each dictionary make a counter for each relevant column(everything bond_flag and before)
            if n<21:
                count_dict[j][i]=0  #Setting these column values to 0.
            else:
                break
    #This will give each value a 1 or 0 so we know which columns in each row need attention
    for i in bad_rows:
        count_dict[i[0]][i[1]]+=1  #This will add 1 at the bad column (i[1]) in row '2' (i[0])
    
    #this new dict will have the column 
    new_dict = {}
    count = 0
    for i in removed_rows:
        new_dict[i]=[]
        for k in count_dict[i]:
            if count_dict[i][k]==1:
                new_dict[i].append(k) #If a colmns value is equal to one we know it's bad so we add it to that rows list
    
    new_df = test.iloc[[x-2 for x in removed_rows]].reset_index(drop=True)  #Adding all the bad rows to a dataframe

    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp: #Temporary file to make changes to
        temp_file_path = tmp.name
    print(new_dict)
    with pd.ExcelWriter(temp_file_path, engine='openpyxl', mode='w') as writer:
        new_df.to_excel(writer, index=False, sheet_name='removed_rows')  #turn dataframe to excel sheet
        worksheet = writer.sheets['removed_rows']
        yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
        for r, br in enumerate(new_dict): #For the bad rows in new_dict
            for i in new_dict[br]:  #For the bad columns in the bad row
                cell = worksheet.cell(r+2, column_dict[i])
                if cell.value=="":
                    cell.value = "Error/Blank"
                cell.fill = yellow_fill
    
    wb_temp = xw.Book(temp_file_path)
    sheet_temp = wb_temp.sheets['removed_rows']            
    if "removed_rows" in [sheet.name for sheet in wb.sheets]:  #If the file is already made then clear the contents so we can rewrite
        removed_sheet = wb.sheets["removed_rows"]
        removed_sheet.clear_contents()  
    else:    #Otherwise make a new file
        removed_sheet = wb.sheets.add(name="removed_rows", after=wb.sheets[-1])
    removed_sheet = wb.sheets["removed_rows"]  #The new sheet added into the p44 data
    dest_range = removed_sheet.range('A1')  #the starting value in the new sheet
    source_range = sheet_temp.range('A1').expand()  #The range we want to take
    source_range.api.Copy(Destination=dest_range.api)  #This copies the value and the highlighted formatting
    wb_temp.close()  #Closing out the temp
    with open(r"P:\SHARED\gtygoff\P44 API Caller\list_RemovedRows", "wb") as f:
        pickle.dump(removed_rows, f)
    sheet.range(2,29).value = "Yes"    
if __name__ == "__main__":
    err_VBA()
    input_file = sys.argv[1]
    #input_file = r"C:\Users\GGSCHIE\Downloads\Copy of +P44 Input Template Accessorials.xlsm"
    CleanData(input_file)

        
    
        
    

        
    
    
    
        
    
    
    
        
    

 
    
            
        
        
        
                    

                    
    
        
            
            
            
        
                
                
    
        

        

        

    
    
    
    
    
