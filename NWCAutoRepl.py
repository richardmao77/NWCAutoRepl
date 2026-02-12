# ***************************************************************** #
# Purpose: Replace ACCAUREP/NWCAUREP MB jobs
# Developed by ISRMAO
# Last Updated: 15-MAY-2024
# Uncommented out DeleteDataInTalbe, fixed was applied on June 13th.
# ***************************************************************** #

import os
import sys
import pyodbc
import configparser
import datetime
import logging
import shutil
import time

# =========================== DEF BLOCK ==========================

''' --------------------------------------------------
Function: DeletRecordsInTalbe
Description: Clear up data in the table
Notes: This is independent connection for purge data
   with real production Access DB location.

-------------------------------------------------- '''
def DeletRecordsInTalbe(mDbPath, mDbName, mSQL):
        
    # Test location of Auto Replenish NCR TST.accdb
    connStr = (
        r"Driver={Microsoft Access Driver (*.mdb, *.accdb)};"
        r"DBQ=" + GetWindowsAbsoluteFilePath(mDbPath) + mDbName + ";"
        )
    
    '''
    # Production location of Auto Replenish.accdb
    connStr = (
        r"Driver={Microsoft Access Driver (*.mdb, *.accdb)};"
        r"DBQ=\\ghnas\access\Branch Folders\Transdis\AutoRep\PythonAccessDBs\Auto Replenish.accdb;"
        )
    '''
    cnxn = pyodbc.connect(connStr)

    try:
        crsr = cnxn.execute(mSQL)
        cnxn.commit()
        crsr.close()
        cnxn.close()
        return True
    
    except pyodbc.ProgrammingError as progErr:
        progErrMsg = f"Error: '{progErr}'"
        logging.info("| " + GetTimeStamp() + "| Pyodbc ProgrammingError occurred with error message: " + progErrMsg)
        return False

    except pyodbc.OperationalError as operErr:
        operErrMsg = f"Error: '{operErr}'"
        logging.info("| " + GetTimeStamp() + "| Pyodbc OperationalError occurred with error message: " + operErrMsg)
        return False

    except Exception as err:
        errMsg = f"Error: '{err}'"
        logging.info("| " + GetTimeStamp() + "| An error occurred with error message: " + errMsg)
        return False

        
def DeleteDataInTalbe(mConnection, mSql):
    try:
        mCursor = mConnection.cursor()
        mCursor.execute(mSql)
        mConnection.commit()
        mCursor.close()
        return True
    
    except pyodbc.ProgrammingError as progErr:
        progErrMsg = f"Error: '{progErr}'"
        logging.info("| " + GetTimeStamp() + "| Pyodbc ProgrammingError occurred with error message: " + progErrMsg)
        return False
    
    except pyodbc.OperationalError as operErr:
        operErrMsg = f"Error: '{operErr}'"
        logging.info("| " + GetTimeStamp() + "| Pyodbc OperationalError occurred with error message: " + operErrMsg)
        return False
    
    except Exception as err:
        errMsg = f"Error: '{err}'"
        logging.info("| " + GetTimeStamp() + "| An error occurred with error message: " + errMsg)
        return False                

''' --------------------------------------------------
Function: ExportStoreOrder
Description: Export store items of the order
Output: total records of the store order

-------------------------------------------------- '''
def ExportStoreOrder(mConnection, mFilePath, mFileName, mSQL, mStore, mInitialLineCount):    
    try:
        
        mCursor = mConnection.cursor()    
        mCursor.execute(mSQL, mStore)
        
        # Loop over the result dataset
        mResult = mCursor.fetchall()
        #print("SQL results: ", mResult)

        '''
        # Create export file by store
        if os.path.isfile(mFilePath + mFileName):
            os.remove(mFilePath + mFileName)        # Delete the file with same file name
        else:
            #print("This file doesn't exist. A new file is created.")
            f = open(mFilePath + mFileName, "x")
            f.close()
        '''
        
        mTotalLine = mInitialLineCount
        # Create export file including all stores from the table
        if os.path.isfile(mFilePath + mFileName) != True:
            #print("This file doesn't exist. A new file is created.")
            logging.info("| " + GetTimeStamp() + "| This file doesn't exist. A new file " + str(mFileName) + " is created. ")
            f = open(mFilePath + mFileName, "x")
            f.close()

        if mResult is None:
            return 0
            
        else:
            # Write THEAD line for the store
            mTotalLine += 1  
            WriteFileLineTpye(mFilePath, mFileName, "THEAD", mStore, mTotalLine, 0)
            
            # Wrte detail lines
            mTotalDetailLine = 0
            for row in mResult:
                mTotalDetailLine += 1
                mTotalLine += 1
                WriteDetailLine(mFilePath, mFileName, row, mTotalLine, mTotalDetailLine)
                #print("row", row)
                
            # Write file tailer
            mTotalLine += 1
            WriteFileLineTpye(mFilePath, mFileName, "TTAIL", mStore, mTotalLine, mTotalDetailLine)
            # Add one line of TTAIL
            mTotalDetailLine += 1
            
            return mTotalDetailLine
            
    except OSError as err:
        #print(f"Error: '{err}'")
        errMsg = "ExportStoreOrder - " + str(mStore) + f"Error: '{err}'"
        logging.error("| " + GetTimeStamp() + "| " + errMsg)
        return 0
        
    finally:
        mCursor.close()


''' ---------------------------------------------------
Function: FormatStringFixedLen
Description: Format string with fixed length requested
    
--------------------------------------------------- '''
def FormatStringFixedLen(strTemp, fixedLen):
    # Pad charactor defined in this case is * for display only
    if strTemp == "None":
        strTemp = ""

    fmtString = "{}0:<{}{}".format('{', fixedLen, '}')
        
    fixedLen_string = fmtString.format(strTemp)
    
    return fixedLen_string


''' ---------------------------------------------------
Function: GetAppSetting
Description: Get application setting by path, file,
   session and key value.
    
--------------------------------------------------- '''
def GetAppSetting(cfgPath, cfgFile, cfgSession, cfgKey):
    try:
        # Read veriables from configuration file
        config = configparser.ConfigParser()
        config.read(os.path.join(cfgPath, cfgFile))

        return config.get(cfgSession, cfgKey)
    
    except Exception as err:
        #print("GetAppSetting ErrMsg:", str(err))
        logging.info("| " + GetTimeStamp() + "| GetAppSetting ErrMsg:" + str(err))
        
        return None

    
''' --------------------------------------------------
Function: GetStoreList
Description: Get stores and add into a tuple
Output: A tuple of stores
-------------------------------------------------- '''
def GetStoreList(mConnection, mSQL):
    
    try:
        mStoreTuple = ""
        mCursor = mConnection.cursor()
        mCursor.execute(mSQL)

        return mCursor
    
    except Exception as err:
        #print("GetStoreList - Error:", str(err))
        logging.info("| " + GetTimeStamp() + "| GetAppSetting ErrMsg:" + str(err))
        return None

''' --------------------------------------------------
Function: GetTimeStamp
Description: Get current time stamp

-------------------------------------------------- '''
def GetTimeStamp():
    curTimeStamp = datetime.datetime.now()
    return str(curTimeStamp)

    
''' --------------------------------------------------
Function: GetWindowsAbsoluteFilePath
Description: Get Windows absolute path based on path
    read from configuration file
Output: Windows absolute path
-------------------------------------------------- '''
def GetWindowsAbsoluteFilePath(filePathFromINI):
    windows_absolute_path = filePathFromINI.replace("/", "\\")
    return windows_absolute_path


''' --------------------------------------------------
Function: WriteDetailLine
Description: Write item record into a flat file

-------------------------------------------------- '''
def WriteDetailLine(mFilePath, mFileName, mRow, mFileLineNumber, mDetailLineNumber):

    # Open a new file and append new record in the file
    f = open(mFilePath + mFileName, "a")
        
    try:
        delimit_char = ''   # delimit to separate each field
        newline = "\n"

        # Write data in required format into a file, one line has 60 characters
        f.write("TDETL" + delimit_char)                                 #TDETL (5)
        f.write(str(mFileLineNumber).zfill(10) + delimit_char)          #FileLineNumber (10)
        f.write(str(mDetailLineNumber).zfill(6) + delimit_char)         #DetailLineNumber (6)
        f.write("SKU" + "0000000000000" + delimit_char)                 #SKU with zeros (16)
        f.write(str(int(mRow[2])).zfill(10) + delimit_char)             #QTY_ORDERED (10)
        f.write(str(mRow[0]).zfill(13) + delimit_char + newline)        #SKU Number (13)
        
    except Exception as err:
        #print("Write File Error: ", err)
        logging.info("| " + GetTimeStamp() + "| Write File Error: " + str(err))
        
    finally:
        f.close()

''' --------------------------------------------------
Function: WriteFileLineTpye
Description: Write line type in the file with
    optional paramenters

-------------------------------------------------- '''
def WriteFileLineTpye(mFilePath, mFileName, mLineType, mStore=0, mLineCount=0, mItemCount=0):

    created_date = datetime.datetime.now().strftime('%Y%m%d')

    # Create export file including all stores from the table
    if os.path.isfile(mFilePath + mFileName) != True:
        #print("This file doesn't exist. A new file is created.")
        logging.info("| " + GetTimeStamp() + "| This file doesn't exist. A new file " + str(mFileName) + " is created. ")
        f = open(mFilePath + mFileName, "x")
        f.close()
            
    # Open a new file and append new record in the file
    f = open(mFilePath + mFileName, "a")
        
    try:
        newline = "\n"
        
        if mLineType.upper() == "FHEAD":
            # Write export file header
            f.write("FHEAD" + "0000000000"
                    + "AROR" + created_date + newline)
            
        elif mLineType.upper() == "THEAD":
            # Write store order header with line count
            f.write("THEAD"
                    + str(mLineCount).zfill(10)
                    + "ST" + mStore.zfill(4) + "000"
                    + "AR" + str(mStore)
                    + newline)
            
        elif mLineType.upper() == "TTAIL":
            # Write store order tailer with line count and count of item in details
            f.write("TTAIL"
                    + str(mLineCount).zfill(10)
                    + str(mItemCount).zfill(6)
                    + newline)
            
        elif mLineType.upper() == "FTAIL":
            # Write file tailer with total line count
            f.write("FTAIL"
                    + str(mLineCount).zfill(10)
                    + str(mItemCount).zfill(6)
                    + newline)
            
    except Exception as err:
        #print("Write File Error: ", err)
        logging.info("| " + GetTimeStamp() + "| Write File Line Tpye Error: " + str(err))
        
    finally:
        f.close()


''' --------------------------------------------------
Function: isFileLocked
Description: Checks to see if a file is locked. Performs three checks
        1. Checks if the file even exists
        2. Attempts to open the file for reading. This will determine if the file has a write lock.
            Write locks occur when the file is being edited or copied to, e.g. a file copy destination
        3. Attempts to rename the file. If this fails the file is open by some other process for reading. The 
            file can be read, but not written to or deleted.
    @param filePath:
-------------------------------------------------- '''        
def isFileLocked(filePath):
    if not (os.path.exists(filePath)):
        print("Not exist")
        return "Not exist"
    try:
        f = open(filePath, 'r')
        f.close()
    except IOError:
        print('Cannot be opened')
        return "Cannot be opened"

    lockFile = filePath + ".lckchk"
    if (os.path.exists(lockFile)):
        os.remove(lockFile)
    try:
        os.rename(filePath, lockFile)
        time.sleep(0.5)
        os.rename(lockFile, filePath)
        time.sleep(0.5)
        print('Unlocked')
        return "Unlocked"
    except WindowsError:
        print('Locked')
        return "Locked"
    
# ======================== END DEF BLOCK ======================


# ################## MAIN SESSION OF CREATING MMS2WMS FILE ##################

def main():
    # ========== Step 00: Declare variables of this mudule ==========
    app_config_path = os.getcwd()
    app_config_file = "NWCAutoReplAppConfig.ini"
    #app_log_full_name = GetAppSetting(app_config_path, app_config_file, 'AppLogDir', 'log_full_name')
    logname = GetAppSetting(app_config_path, app_config_file, 'AppLogDir', 'LOGDIR') + 'NWCAutoRepl_' + datetime.datetime.now().strftime("%Y%m%d%H%M%S") + '.log'
    i = 0
    #Check if log file name already exists and add digit at the end
    while os.path.exists(logname):
        i = i + 1
        logname = GetAppSetting(app_config_path, app_config_file, 'AppLogDir', 'LOGDIR') + 'NWCAutoRepl_' + datetime.datetime.now().strftime("%Y%m%d%H%M%S") + '_' + str(i) + '.log'
        
    logging.basicConfig(level = logging.INFO, filename = logname)

    db_src_dir = GetAppSetting(app_config_path, app_config_file, 'MSAccessDB', 'aurep_db_dir')
    db_file_name = GetAppSetting(app_config_path, app_config_file, 'MSAccessDB', 'db_file_name')
    
    dest_dir = GetAppSetting(app_config_path, app_config_file, 'FileDir', 'dest_dir')
    work_dir = GetAppSetting(app_config_path, app_config_file, 'FileDir', 'work_dir')
    bkp_dir = GetAppSetting(app_config_path, app_config_file, 'FileDir', 'file_bkp_dir')
    bkp_file_mask = GetAppSetting(app_config_path, app_config_file, 'FileExt', 'file_bkp_ext')

    except_dir = GetAppSetting(app_config_path, app_config_file, 'FileDir', 'file_except_dir')
    except_file_mask = GetAppSetting(app_config_path, app_config_file, 'FileExt', 'file_err_ext')

    # Defined queries for exporting store orders of Auto Replenishment
    sSQL_Stores = "SELECT DISTINCT STORE FROM [AR STORE ORDERS] WHERE STORE > 0"
    
    
    sSQL_Store_Order = "SELECT SKU,UPC,QTY_ORDERED,EXTERNAL_ORDER_NO "\
                       "FROM [AR STORE ORDERS] "\
                       "WHERE STORE = ? "

    sSQL_ClearTable = "DELETE * FROM [AR STORE ORDERS]"

    try:
        # ========== Step 01: Open connection to access MS Access DB ===================
        time_stamp = datetime.datetime.now()
        created_date = datetime.datetime.now().strftime('%Y%m%d')
        logging.info("| " + GetTimeStamp() + "| Start to get NWC auto replenishment data... ")

        connection_string = 'Driver={Microsoft Access Driver (*.mdb, *.accdb)};DBQ=' + GetWindowsAbsoluteFilePath(db_src_dir) + db_file_name + ';'
        #print("connection_string: ",connection_string )
        connection = pyodbc.connect(connection_string)

        # ========== Step 02: Get store list from source table =========================
        # File name is defined for all stores in use
        file_name = "ar_orders" + str(created_date) + ".001"
        logging.info("| " + GetTimeStamp() + "| Create file " + file_name)
            
        # ========== Step 03: Loop thru store list and export order details ============
        file_total_line = 0
        result = GetStoreList(connection, sSQL_Stores)
        if result == None:
            mError = "There is no store in source MS Access table - [AR STORE ORDERS]"
            #print("Error: ", mError)
            logging.error("| " + GetTimeStamp() + "| OSError: "  + mError)
            sys.exit(1)
        else:
            for store in result:
                # In store tuple, each value of the list looks like (###,), extract store number from it
                store_number = str(store)[1:-2]
                #print("Store: ", store_number)
                logging.info("| " + GetTimeStamp() + "| Store: " + str(store_number))

                if store_number == "":
                    #print("The store list is empty for this run.")
                    logging.info("| " + GetTimeStamp() + "| NWCAUREP list is empty for this run.")
                    
                else:
                    # Get store order data by store number
                    logging.info("| " + GetTimeStamp() + "| store nunber is " + str(store_number))
            
                    # File name is defined for all stores in use ###################################
                    #created_date = datetime.datetime.now().strftime('%Y%m%d')
                    #file_name = "ar_orders" + str(created_date) + ".001"
                    #logging.info("| " + GetTimeStamp() + "| Create file " + file_name)

                    # Write file header
                    if file_total_line == 0:
                        WriteFileLineTpye(work_dir, file_name, "FHEAD", 0, 0, 0)
                
                    store_total_detail_line = ExportStoreOrder(connection, work_dir, file_name, sSQL_Store_Order, store_number, file_total_line)
                    file_total_line = file_total_line + store_total_detail_line + 1 
                    #print("Total items store Ordered: ", store_total_detail_line)
                    logging.info("| " + GetTimeStamp() + "| Total items store Ordered: " + str(store_total_detail_line))
            
                    # ---------- Log status ----------
                    if store_total_detail_line > 0:
                        #print("Export is complete - ", file_name)
                        logging.info("| " + GetTimeStamp() + "| Export is complete for store [" + str(store_number)
                                     + "] with total items " + str(store_total_detail_line) + " in the file " + file_name)
            
                    else:
                        #print("No data exported into the file ", file_name)
                        logging.info("| " + GetTimeStamp() + "| No data exported into the file for store [" + str(store_number)
                                     + "] in the file " + file_name)
            
            # Write file trailer to finalize file export
            if file_total_line == 0:
                WriteFileLineTpye(work_dir, file_name, "FHEAD", 0, 0, 0)
                WriteFileLineTpye(work_dir, file_name, "FTAIL", 0, 1, 0)
                logging.info("| " + GetTimeStamp() + "| Not data in source table, file is EMPTY. ")
                connection.close()
                logging.info("| " + GetTimeStamp() + "| Close database connection for exporting data. ")
                
            else:
                WriteFileLineTpye(work_dir, file_name, "FTAIL", 0, file_total_line + 1, file_total_line)              
    
            # ========== Step 04: Clean up data in exporting table =========================
            if file_total_line > 0:
                logging.info("| " + GetTimeStamp() + "| All store order data from source table exported completely. ")
                connection.close()
                logging.info("| " + GetTimeStamp() + "| Close database connection for exporting data. ")
                
                logging.info("| " + GetTimeStamp() + "| Ready to Clean up data from source table... ")
                if DeletRecordsInTalbe(db_src_dir, db_file_name, sSQL_ClearTable) != True:
                    logging.info("| " + GetTimeStamp() + "| Clean up data from source table after exporting failed. ")
                else:
                    logging.info("| " + GetTimeStamp() + "| Clean up data from source table after exporting completed. ")
            
            # ========== Step 05: Copy file into destination and backup folders =========================            
            i = 1
            output_file = work_dir + file_name
            file_status = isFileLocked(output_file)
            while (file_status != "Unlocked") and i < 21:
                logging.info("| " + GetTimeStamp() + "| File is " + isFileLocked(output_file))
                time.sleep(5)
                if file_status == "Not exist":
                   i = i + 4
                else:
                   i = i + 1
                file_status = isFileLocked(output_file)
            
            
            if file_status == "Unlocked":
                logging.info("| " + GetTimeStamp() + "| Copy file '" + output_file + "' to backup '" + bkp_dir + "'")
                bkp_file = bkp_dir + file_name
                shutil.copyfile(output_file, bkp_file)
                
                logging.info("| " + GetTimeStamp() + "| Copy file '" + file_name + "' to destination folder '" + dest_dir + "'")
                dest_file = dest_dir + file_name
                #shutil.copyfile(output_file, dest_file)
                shutil.copy2(output_file, dest_dir)
            
            else:
                logging.error("| " + GetTimeStamp() + "| File '" + file_name + "' is " + file_status)
                sys.exit(1)
                
            #Remove file from working folder
            if os.path.isfile(output_file) and os.path.isfile(bkp_dir + file_name):
                logging.info("| " + GetTimeStamp() + "| Remove file from working folder")
                
                os.remove(output_file)
                logging.info("| " + GetTimeStamp() + "| Temporary file removed")
                
            # ========== Step 07: Close connection of accessing MS Access DB ===============
            #print("End of running NWC AutoReplenish scritp!")
            logging.info("| " + GetTimeStamp() + "| End of exporting NWCAUREP files. ")
            sys.exit(0)
        
    except OSError as err:
        #print("OSError:", err)
        logging.error("| " + GetTimeStamp() + "| OSError: "  + str(err))
        sys.exit(1)
        
    except Exception as err:
        #print(f"Unexpected {err=}, {type(err)=}")
        logging.error("| " + GetTimeStamp() + "| " + f"Unexpected {err=}, {type(err)=}")
        sys.exit(2)
    
    # ========== End of MAIN session ===============================


# ########## CALL MAIN SESSION ##########
if __name__ == '__main__':
    main()

