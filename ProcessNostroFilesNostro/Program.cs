using System;
using System.Collections.Generic;
using System.Configuration;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.IO;
using GemBox.Spreadsheet;
using System.Data;

namespace ProcessNostroFilesNostro
{
    class Program
    {

        static Dictionary<string, int> sheetDic;
        static Dictionary<string, int> sheetDicM;
        static Dictionary<string, int> headerDic;
        static string[] sheetList = new string[32];
        static string[] sheetListSum = new string[32];
        //        static string[] headerList;
        static FieldParameters[] headerList;
        static void Main(string[] args)
        {
            Console.WriteLine("Starting update");
            int ret = ProcessFiles();
            Console.WriteLine("End update");
            Environment.Exit(ret);
        }
        static int ProcessFiles()
        {
            string Query11 = @"SELECT        TOP (1) UpdateFlag
FROM            DB_holding_Nostro_Next.dbo.tblStateFlags";
            int UpdateFlag = Methods.GetInt(Query11);
            if(UpdateFlag==0)
            {
                Console.WriteLine("Update Flag = 0");
                return 0;
            }
//            string Query1 = @"SELECT        sheet_id, sheet_name
//FROM tRef_Sheets
//ORDER BY sheet_id";
//            DataTable dtSheets = Methods.FillTable(Query1);
//            for (int i = 0; i < dtSheets.Rows.Count; i++) sheetList[(int)dtSheets.Rows[i][0]] = dtSheets.Rows[i][1].ToString();
           string Query1 = @"SELECT        sheet_id, sheet_name, sheet_name_sum
FROM tRef_Sheets
ORDER BY sheet_id";
            DataTable dtSheets = Methods.FillTable(Query1);
            for (int i = 0; i < dtSheets.Rows.Count; i++)
            {
                sheetList[(int)dtSheets.Rows[i][0]] = dtSheets.Rows[i][1].ToString();
                sheetListSum[(int)dtSheets.Rows[i][0]] = dtSheets.Rows[i][2].ToString();
            }

            Query1 = @"SELECT        sheet_name, sheet_id
FROM tRef_SheetKey";
            DataTable dtSK = Methods.FillTable(Query1);
              sheetDic = dtSK.AsEnumerable().ToDictionary<DataRow, string, int>(row => row.Field<string>(0), row => row.Field<int>(1));
            Query1 = @"SELECT        sheet_name, sheet_id as Id
FROM            tRef_SheetKeyMain";
            DataTable dtSKM1 = Methods.FillTable(Query1);
              sheetDicM = dtSKM1.AsEnumerable().ToDictionary<DataRow, string, int>(row => row.Field<string>(0), row => row.Field<int>(1));
            Query1 = @"SELECT        par, param_id as Id
FROM            tRef_ParamKey";
            DataTable dtHd = Methods.FillTable(Query1);
            headerDic = dtHd.AsEnumerable().ToDictionary<DataRow, string, int>(row => row.Field<string>(0), row => row.Field<int>(1));
            Query1 = @"SELECT        0 AS param_id, 'noname' AS field_name, 'no' as  field_type, 'no' as param_heb_name
UNION ALL
SELECT       param_ID, field_name, isnull(field_type, 'no') as field_type, param_heb_name

FROM            tRef_Parameters
ORDER BY param_ID";
            DataTable dtHdList = Methods.FillTable(Query1);

            headerList = dtHdList.AsEnumerable().Select(row => new FieldParameters
            {
                fId = row.Field<int>(0),
                fName = row.Field<string>(1),
                fType = row.Field<string>(2),
                fHebName = row.Field<string>(3)
            }).ToArray();
            //  headerList= dtHdList.AsEnumerable().Select(r => r.Field<string>("field_name")).ToArray();

            string filePathLog = ConfigurationManager.AppSettings["NostroLogPath"].ToString();
            StreamWriter sw = new StreamWriter(filePathLog + "log_" + DateTime.Today.ToString("yyyyMMdd"), true, Encoding.GetEncoding(1255));
            sw.WriteLine("Start " + DateTime.Now.ToString());
            int ret = 0;
            try
            {
                Query1 = @"SELECT TOP (1) report_date
FROM            FundProcessStateHistory
ORDER BY report_date DESC";
                Query1 = @"SELECT TOP (1) ReportDate
FROM            DB_holding_Nostro_Next.dbo.tblStateFlags
ORDER BY ReportDate DESC";
                DateTime ReportDate = Methods.GetDate(Query1);
                string dirPathBase = ConfigurationManager.AppSettings["FilesSourcePath"].ToString();
                string dirPath = dirPathBase + ReportDate.Year.ToString() + @"\" + (ReportDate.Month / 3).ToString() + @"\";

                string[] filePaths = Directory.GetFiles(dirPath);
                int iii = -1;
                foreach (string filePath in filePaths)
                {
                    FileInfo fi = new FileInfo(filePath);
                   iii++;
               //if (iii < 89) continue;
                    string Period = "";
                    int Version_Id = 0;
                    int regNumber = 0;
                    string fund_type_id = "";
                    int Fund_id = 0;
                    int Fund_id_File = 0;
                    string regName = "";
                    string fundName = "";
                    bool isGood = CheckFileName(filePath, ReportDate, fi.LastWriteTime, out Period, out Version_Id, out regNumber, out regName, out fund_type_id, out Fund_id, out fundName);
                    //    if (fund_type_id != "B") continue;
                    Console.WriteLine(iii + " - " + isGood + " - " + filePath);
                    sw.WriteLine(iii + " - " + isGood + " - " + filePath);
                    if (isGood)
                    {
                        Period = "20" + Period.Substring(2, 2) + "-" + (int.Parse(Period.Substring(0, 2)) * 3).ToString("00");
//                        string Query = @"SELECT        TOP (1) report_date
//FROM            trefm_PriceHistory where report_date >'" + Period  +"-15' " + 
//"ORDER BY report_date ";
                        Period = Period.Replace("-", "");
                        //DateTime ReportDate = Methods.GetDate(Query);
                        if (Period != ReportDate.ToString("yyyyMM"))
                        {
                            string Query2 = @"INSERT INTO FundProcessErrors
                         (FileName, Error)
VALUES        ('" + filePath.Substring(filePath.LastIndexOf(@"\")) + "', N' תקופה שגויה')";
                            Methods.ExecNonQuery(Query2);
                            string Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_id + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + filePath.Substring(filePath.LastIndexOf(@"\") + 1) +
"'," + Fund_id + "," + Version_Id + ", 'נכשל בקליטה'  ," + "3" + "," + "''" + ", 'תאריך לא תואם')";
                            Methods.ExecNonQuery(Query111);

                        }
                        else
                        {
                            ProcessFileGemBox(filePath, dirPath, Period, Version_Id, ReportDate, regNumber, regName, fund_type_id, Fund_id, fundName, sw);
                         string   Query = @"UPDATE       FundProcessStateHistory
SET                wrTime = '" + fi.LastWriteTime.ToString("yyyy-MM-dd HH:mm:ss") + @"' 
            WHERE(regNumber = " + regNumber + ") AND (Fund_Praedicta_id = " + Fund_id + ") and report_date='" + ReportDate.ToString("yyyy-MM-dd") + "'";
                            Methods.ExecNonQuery(Query);
                        }
                    }
                    //  ProcessFileGemBox(filePath, dirPath, Period, Version_Id, sheetDic, sheetDicM);
                    //  iii++;
                    //Query1 = @"exec db_holding_Nostro_Next.dbo.UpdateHoldingMofFromPraedicta '" + ReportDate.ToString("yyyy-MM-dd") + "'";
                    //Methods.ExecNonQuery(Query1);
                    //Query1 = @"exec db_holding_Nostro_Next.dbo.UpdateHoldingMof '" + ReportDate.ToString("yyyy-MM-dd") + "'";
                    //Methods.ExecNonQuery(Query1);
                }

            }
            catch (Exception ex)
            {
                sw.Write(DateTime.Now.ToString());
                sw.Write(ex.ToString());
                ret = 1;
            }
            finally
            {
                sw.WriteLine("End " + DateTime.Now.ToString());
                sw.Close();
                //                string Query = @"UPDATE    etfIsUpdateInProgress
                //SET              isUpdate = 0";
                //                Methods.ExecNonQuery(Query);

            }
            return ret;

        }
        static bool CheckFileName(string fileNameFull, DateTime ReportDate, DateTime wrTime, out string Period, out int Version_id, out int regNumber, out string regName,
            out string fund_type_id, out int Fund_id, out string Fund_Name)
        {
            string Query = "";
            regName = "";
            Fund_Name = "";
            string curPeriod = "0" + (ReportDate.Month / 3).ToString() + (ReportDate.Year - 2000).ToString();
            int stPos = fileNameFull.LastIndexOf("\\");
            int enPos = fileNameFull.LastIndexOf(".");
            string fileName = fileNameFull.Substring(stPos + 1, enPos - stPos - 1);
            string[] fileParts = fileName.Split(new char[] { '_' });
            Fund_id = 0;
            string Fund_type_id = "";
            regNumber = 0;
            int Corporation_id = 0;
            Period = "";
            Version_id = 0;
            int UploadOrder = 0;
             fund_type_id = "";
            if (fileParts.Length > 6 || fileParts.Length < 5)
            {
                Query = @"INSERT INTO FundProcessErrors
                         (  FileName, Error)
VALUES        ('" + fileName + "', N'שם קובץ שגוי')";
                Methods.ExecNonQuery(Query);
                return false;
            }
            bool isValid;
            string Nostro = "";

            if (fileParts.Length == 5)
            {
                #region
                Fund_type_id = fileParts[0].ToUpper();
                if (!(Fund_type_id == "A") && !(Fund_type_id == "L") && !(Fund_type_id == "NL"))
                {
                    Query = @"INSERT INTO FundProcessErrors
                         (Error)
VALUES        (N'סוג קרן שגוי  " + fileName + "')";
                    Methods.ExecNonQuery(Query);
                    return false;
                }
                Nostro = fileParts[1].ToLower();
                if (!(Nostro == "nostro"))
                {
                    Query = @"INSERT INTO FundProcessErrors
                         (Error)
VALUES        (N'שם nostro שגוי  " + fileName + "')";
                    Methods.ExecNonQuery(Query);
                    return false;
                }
                isValid = int.TryParse(fileParts[2], out Corporation_id);
                if (!isValid)
                {
                    Query = @"INSERT INTO FundProcessErrors
                         (Error)
VALUES        (N'מספר חברה מנגלת שגוי  " + fileName + "')";
                    Methods.ExecNonQuery(Query);
                    return false;
                }
                Period = fileParts[3];
                if (Period != curPeriod)
                {
                //    Result = "תאריך שגוי";
                    Query = @"INSERT INTO FundProcessErrors
                         (Error)
VALUES        (N'תקופה שגויה  " + fileName + "')";
                    Methods.ExecNonQuery(Query);
                    return false;
                }
                isValid = int.TryParse(fileParts[4], out Version_id);
                if (!isValid)
                {
                    Query = @"INSERT INTO FundProcessErrors
                         (Error)
VALUES        (N'גירסה שגויה  " + fileName + "')";
                    Methods.ExecNonQuery(Query);
                    return false;
                }
                UploadOrder = Version_id;

                #endregion
            }
            else if (fileParts.Length == 6)
            {
                #region
                isValid = int.TryParse(fileParts[0], out Version_id);
                if (!isValid)
                {
                    Query = @"INSERT INTO FundProcessErrors
                         (Error)
VALUES        ('גירסה שגויה  " + fileName + "')";
                    Methods.ExecNonQuery(Query);
                    return false;
                }
                Fund_type_id = fileParts[1].ToUpper();
                if (!(Fund_type_id == "A") && !(Fund_type_id == "L") && !(Fund_type_id == "NL"))
                {
                    Query = @"INSERT INTO FundProcessErrors
                         (Error)
VALUES        (N'סוג קרן שגוי  " + fileName + "')";
                    Methods.ExecNonQuery(Query);
                    return false;
                }
                Nostro = fileParts[2].ToLower();
                if (!(Nostro == "nostro"))
                {
                    Query = @"INSERT INTO FundProcessErrors
                         (Error)
VALUES        (N'שם nostro שגוי  " + fileName + "')";
                    Methods.ExecNonQuery(Query);
                    return false;
                }
                isValid = int.TryParse(fileParts[3], out Corporation_id);
                if (!isValid)
                {
                    Query = @"INSERT INTO FundProcessErrors
                         (Error)
VALUES        (N'מספר חברה מנגלת שגוי  " + fileName + "')";
                    Methods.ExecNonQuery(Query);
                    return false;
                }
                Period = fileParts[4];
                if (Period != curPeriod)
                {
                    //Result = "תאריך שגוי";
                    Query = @"INSERT INTO FundProcessErrors
                         (Error)
VALUES        (N'תקופה שגויה  " + fileName + "')";
                    Methods.ExecNonQuery(Query);
                    return false;
                }
                isValid = int.TryParse(fileParts[5], out UploadOrder);
                if (!isValid)
                {
                    Query = @"INSERT INTO FundProcessErrors
                         (Error)
VALUES        (N'גירסה שגויה  " + fileName + "')";
                    Methods.ExecNonQuery(Query);
                    return false;
                }
                #endregion
            }
            // check fund and manager number
            #region
            fund_type_id = Fund_type_id.ToUpper();
            Query = @"SELECT      TOP (1)      Fund_Praedicta_id
FROM            FundProcessStateHistory
WHERE      (regNumber = " + Corporation_id + ") AND    (Fund_Type = '" + fund_type_id + "') and report_date = '" + ReportDate.ToString("yyyy-MM-dd") + "'";
            int FundId = Methods.GetInt(Query);
            if (FundId == 0)
            {

                    Query = @"INSERT INTO FundProcessErrors
                         (FileName, Error)
VALUES        ('" + fileName + "', N'מספר קרן לא נמצא ברשימה')";
                    Methods.ExecNonQuery(Query);
                    return false;
               
            }
            Query = @"SELECT        TOP (1) regNumber
FROM            FundProcessStateHistory
WHERE        (regNumber = " + Corporation_id + ")";
            int CorporationId = Methods.GetInt(Query);
            if (CorporationId == 0)
            {
                Query = @"INSERT INTO FundProcessErrors
                         (FileName, Error)
VALUES        ('" + fileName + "', N'מספר חברה מנהלת לא נמצא ברשימה')";
                Methods.ExecNonQuery(Query);
                return false;

            }
            regNumber = Corporation_id;

            Query = @"SELECT        wrTime
FROM            FundProcessStateHistory
WHERE        (Fund_Praedicta_id = " + FundId + ") AND report_date = '" + ReportDate.ToString("yyyy-MM-dd") + "'";
            DateTime wrTimeOld = Methods.GetDate(Query);
            TimeSpan ts = wrTime - wrTimeOld;
            if (ts.TotalSeconds<2) return false;
           Fund_id = FundId;
            Query = @"SELECT        regName
FROM            FundProcessStateHistory
WHERE        (Fund_Praedicta_id = " + FundId + ") AND report_date = '" + ReportDate.ToString("yyyy-MM-dd") + "'";
            regName = Methods.GetString(Query);
            Query = @"SELECT        Name_short
FROM            FundProcessStateHistory
WHERE        (Fund_Praedicta_id = " + FundId + ") AND report_date = '" + ReportDate.ToString("yyyy-MM-dd") + "'";
            Fund_Name = Methods.GetString(Query);

            #endregion


            //  if (fund_type_id == "P") Fund_id = 100000000 + Fund_id;
            Query = @"INSERT INTO FundProcessLog
                         (Fund_id, Fund_type_id, Corporation_id, Period, Version_id, UploadOrder)
VALUES        (" + Fund_id + ",'" + Fund_type_id + "'," + Corporation_id + ",'" + Period + "'," + Version_id + "," + UploadOrder + ")";
            Methods.ExecNonQuery(Query);

            
            Query = @"UPDATE       FundProcessStateHistory
SET                PreliminaryStage = N'הוגש'
WHERE    (regNumber = " + Corporation_id + ") AND (Fund_praedicta_id = " + FundId + @") AND (Report_date = '" + ReportDate.ToString("yyyy-MM-dd") + "')";
            Methods.ExecNonQuery(Query);
            return true;

        }
        static void ProcessFileGemBox(string filePath, string dirPath, string Period, int file_version, DateTime ReportDate, int regNumber, string regName,
            string fund_type_id, int fund_id, string fundName, StreamWriter sw)
        {
            bool isPass = true;
            //  Period = Period.Substring(2, 2) + Period.Substring(0, 2);
            string fileName = filePath.Substring(filePath.LastIndexOf(@"\") + 1);
            string fileName1 = fileName;
            string Query111 = @"DELETE FROM tHist_CheckRep
            WHERE (report_date = '" + ReportDate.ToString("yyyy-MM-dd") + "') AND (fund_id = " + fund_id + ")";
            Methods.ExecNonQuery(Query111);

            try
            {
                var b = System.IO.File.ReadAllBytes(filePath);
            }
            catch (Exception ex)
            {
                sw.WriteLine(filePath);
                sw.WriteLine(ex.ToString());
               // File.Copy(filePath, dirPath + @"\Broken\" + fileName1, true);
                //run_result = 500;
                //last_run_result_description = ex.Message;
                //IsSuccess = false;
            }
            string Query5 = "";
            try
            {
                string QueryDel = @"DELETE FROM tSource_HoldingData
WHERE        (Period = " + Period + ") AND (Fund_ID = " + fund_id + ")";
                Methods.ExecNonQuery(QueryDel);
                string Query4 = @"DELETE FROM tHist_HoldingDataMov
WHERE        (ReportDate = '" + ReportDate.ToString("yyyy-MM-dd") + "') AND (fund_id = " + fund_id + ")";
                Methods.ExecNonQuery(Query4);
                SpreadsheetInfo.SetLicense("EJ34-718I-2SZY-IQRJ");
                var workbook = ExcelFile.Load(filePath);
                string startQuery = @"INSERT INTO tSource_HoldingData
                         (nn, Period, file_name, Fund_ID, sheet_local_index, sheet_name, nn_parameters, sheet_id, nn_title, file_version,  Type_ClientMov, F0_Title";
                string startQueryS = "";
                //     string Period = "201703";
                // D:\WorknetMof\Mov_2017_1_ALL\512237744_p659_0117_1.xlsx
                string file_name = fileName;
                fileName = fileName.Substring(0, fileName.IndexOf("."));
                string[] fileNameS = fileName.Split(new char[] { '_' });
               // string Fund_ID = fileNameS[1].Substring(1);
                string Fund_ID = fund_id.ToString();
                // string file_version = fileNameS[3];
                int sheet_id = 0;
                int sheet_local_index = 0;
                string sheet_name = "";
                int nn_title = 0;
                int Type_ClientMov = 1;
                int nn_parameters = 0;
                double floatVal = 0;
                float realVal = 0;
                int jjjjjjj = 0;
                try
                {
                    int i = 1;
                    int[] arrSheetCheck = new int[32];
                    double[] arrSheetCheckVal = new double[32];
                    for (int iii = 0; iii < 32; iii++) arrSheetCheckVal[iii] = -1000000.0;

                    bool isFirstSheetProcess = false;
                    foreach (var worksheet in workbook.Worksheets)
                    {
                        string Query = "";
                        sheet_id = i - 1;
                        sheet_local_index = sheet_id;
                        i++;
                        sheet_name = worksheet.Name.Trim();
                        if (sheet_name.LastIndexOf("_") != -1) sheet_name = sheet_name.Substring(0, sheet_name.LastIndexOf("_"));
                        CellRange cl1 = worksheet.GetUsedCellRange(false);
                        if (cl1 == null) continue;
                        var dataTable = worksheet.CreateDataTable(new CreateDataTableOptions()
                        {
                            StartRow = cl1.FirstRowIndex,
                            StartColumn = cl1.FirstColumnIndex,
                            NumberOfRows = cl1.LastRowIndex - cl1.FirstRowIndex + 1,
                            NumberOfColumns = cl1.LastColumnIndex - cl1.FirstColumnIndex + 1,
                            ExtractDataOptions = ExtractDataOptions.SkipEmptyRows
                        });
                        startQueryS = startQuery;
                        int nInLastCol = cl1.LastColumnIndex - cl1.FirstColumnIndex + 1;
                        if (nInLastCol > 30) nInLastCol = 30;
                        for (int j = 1; j < nInLastCol; j++) startQueryS += ", F" + j;
                        startQueryS += @") Values
                    ";
                        Query = startQueryS;
                        string endQuery = "";
                        if (!sheetDic.ContainsKey(sheet_name))
                        {
                            if (sheet_name == "עדכונים") continue;
                            Query = @"INSERT INTO FundProcessErrors
                         (FileName, Error)
VALUES        ('" + fileName + "', N'שם הגלעון  שגוי - " + sheet_name + "')";
                            Methods.ExecNonQuery(Query);
                            //if (sheet_name.IndexOf("Sheet") == -1) return;
                            //else continue;
                            Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + fund_id + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + fileName +
"'," + fund_id + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "'שים לב! קיים גיליון עם שם שגוי'" + ",  N'שם גיליון \"" + sheet_name + "\" אינו תקין')";
                            Methods.ExecNonQuery(Query111);
                            Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_ID + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
            ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + file_name +
            "'," + Fund_ID + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "'שים לב! לקובץ נוסף גיליון'" +
            ",  N'אין לבצע כל שינוי במבנה הדוח - שם גיליון \"" + sheet_name + "\" מיותר')";
                            Methods.ExecNonQuery(Query111);
                            isPass = false;
                            continue;
                        }

                        int sheetId = sheetDic[sheet_name];
                        if (sheet_id == 0 & sheetId != 0)
                        {
                            Query = @"INSERT INTO FundProcessErrors
                         (FileName, Error)
VALUES        ('" + fileName + "', N' הגיליון הראשון שגוי - " + sheet_name + "')";
                            Methods.ExecNonQuery(Query);
                            Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + fund_id + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + fileName +
"'," + fund_id + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "'שים לב! הגיליון הראשון \"סכום נכסי הקרן\" אינו תקין'" +
                                ", N'שם הגיליון הראשון אינו \"סכום נכסי הקרן\"')";
                            Methods.ExecNonQuery(Query111);
                            return;
                        }

                        arrSheetCheck[sheetId] = sheetId;
                        List<string[]> rows = new List<string[]>();
                        int jj = 0;
                        foreach (DataRow drow in dataTable.Rows)
                        {
                            string[] cells = drow.ItemArray.Select(x => x.ToString()).ToArray();
                            rows.Add(cells);
                            endQuery = @" (" + jj + ", " + Period + ", '" + file_name + "', " + Fund_ID + ", " + sheet_local_index + ", N'" + sheet_name + "', " +
       nn_parameters + ", " + sheetId + ", " + nn_title + ", " + file_version + ", " + Type_ClientMov + ", N'" + ((cells[0] == null) ? "null" : cells[0].ToString()).Replace("'", "''") + "'";
                            for (int k = 1; k < nInLastCol; k++) endQuery += ", N'" + ((cells[k] == null) ? "null" : cells[k].ToString()).Replace("'", "''") + "'";
                            Query += endQuery + "), ";

                            jj++;
                        }
                        Query = Query.Substring(0, Query.Length - 2);
                         Methods.ExecNonQuery(Query);
                        int firstRow = 0, headerRow = 0, firstColumn = 0, lastColumn = 0;
                        FieldParameters[] fieldArray = new FieldParameters[30];
                        if (sheetId == 0)
                        {
                            #region
                            if (rows.Count < 10)
                            {
                                Query = @"INSERT INTO FundProcessErrors
                         (FileName, Error)
VALUES        ('" + fileName + "', N' הגלעון הראשון שגוי - " + sheet_name + "')";
                                Methods.ExecNonQuery(Query);
//                                Query111 = @"INSERT INTO tHist_CheckRep
//                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
//VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + fund_id + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
//                                ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + fileName +
//                                "'," + fund_id + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "'שים לב! הגיליון הראשון \"סכום נכסי הקרן\" אינו תקין'" +
//                                    ",   N'שם הגיליון הראשון אינו \"סכום נכסי הקרן\"')";
//                                Methods.ExecNonQuery(Query111);
                                return;
                            }
                             firstRow = -1;
                            int valColumn = -1;
                            int curRow = 0;
                            for (int k = 2; k < 10; k++)
                            {
                                if (rows[k][1].Length > 8 && rows[k][1].Substring(0, 9) == "שווי הוגן")
                                {
                                    firstRow = k;
                                    valColumn = 1;
                                    break;
                                }
                                if (rows[k][2].Length > 8 && rows[k][2].Substring(0, 9) == "שווי הוגן")
                                {
                                    firstRow = k;
                                    valColumn = 2;
                                    break;
                                }

                            }
                            if (firstRow == -1)
                            {
                                Query = @"INSERT INTO FundProcessErrors
                         (FileName, Error)
VALUES        ('" + fileName + "', N' הגלעון הראשון שגוי - " + sheet_name + "')";
                                Methods.ExecNonQuery(Query);
                                Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + fund_id + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
   ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + fileName +
   "'," + fund_id + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "''" + ", N' הגיליון הראשון שגוי - " + sheet_name + "')";
                                Methods.ExecNonQuery(Query111);
                                return;
                            }
                            bool isFound = false;
                            for (int k = firstRow + 1; k < firstRow + 5; k++)
                            {
                                //  curRow = k; //לפי שווי הוגן
                                if (rows[k][valColumn - 1].IndexOf("לפי שווי הוגן") != -1)
                                {
                                    curRow = k;
                                    isFound = true;
                                    break;
                                }
                            }
                            if (!isFound)
                            {
                                Query = @"INSERT INTO FundProcessErrors
                         (FileName, Error)
VALUES        ('" + fileName + "', N'בסכום נכסי הקרן חסרה שורה 1. נכסים המוצגים לפי שווי הוגן')";
                                Methods.ExecNonQuery(Query);
                                Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + fund_id + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
   ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + fileName +
   "'," + fund_id + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "'המלל המופיע בשורה זו אינו תקין'" + ", N'שים לב! המלל: \"נכסים המוצגים לפי שווי הוגן\" בגיליון \"סכום נכסי הקרן\" אינה תקינה ')";
                                Methods.ExecNonQuery(Query111);
                                return;
                            }
                            if (!isFirstSheetProcess)
                            {
                               if (! checkFundData(Fund_ID, sheet_name, sheetId, rows, firstRow, valColumn - 1, firstRow,
    ReportDate, regNumber, regName, fundName, fund_type_id, file_name, file_version))
                                    isPass =false;

                                isFirstSheetProcess = true;
                            }

                            int typeId = -1;
                            isFound = false;
                            firstRow = curRow + 1;
                            float curValue = 0, curPercent = 0;
                            bool isValue = false;
                            string Query1 = @"INSERT INTO tHist_HoldingDataMovSum
                         (Period, file_name, Fund_ID, sheet_id, market_cap, cost, applied_report, percentage_of_total_assets_value, type_id)
VALUES ";
                            double CapVal = 0;
                            double CostVal = 0;
                            double AppliedVal = 0;
                            float PercVal = 0;
                            string NBSP = Char.ConvertFromUtf32(160);
                            for (int k = firstRow; k < firstRow + 32; k++)
                            {
                                string curSheet = rows[k][valColumn - 1].Replace(NBSP,"").Replace("''","\"").Replace(") ",")").Trim();
                                if (curSheet == "") break;
                                if (curSheet.IndexOf("בהתאם")>=0) break;
                                if (sheetDicM.ContainsKey(curSheet))
                                {
                                    sheetId = sheetDicM[curSheet];

                                    if (sheetId < 0)
                                    {
                                        typeId = sheetId;
                                        continue;
                                    }
                                    if(typeId==-2) sheetId =  TransformSheetId(sheetId);
                                    if(typeId==-3)
                                    {
                                        if (sheetId == 4) sheetId = 26;
                                        if (sheetId == 14) sheetId = 27;
                                    }
                                    if (checkSumValues(rows[k][valColumn], rows[k][valColumn + 1], rows[k][valColumn + 2], rows[k][valColumn + 3], out CapVal, out CostVal, out AppliedVal, out PercVal))
                                    {
                                        if (arrSheetCheckVal[sheetId] != -1000000.0)
                                        {
                                            Query = @"INSERT INTO FundProcessErrors
                         (FundId, SheetId, nRow, nColumn, FileName, Error)
VALUES        (" + Fund_ID + ", " + sheetId + ", " + k + ", " + valColumn + ", '" + fileName + "', N' נתונים שגויים - " + rows[k][valColumn] + " " + rows[k][valColumn + 1] + " " + sheet_name + " ')";
                                            Methods.ExecNonQuery(Query);
                                            Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_ID + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
                            ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + file_name +
                            "'," + Fund_ID + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "'שים לב! לקובץ נוסף גיליון'" +
                            ",  N'אין לבצע כל שינוי במבנה הדוח - שם גיליון \"" + curSheet + "\" מיותר')";
                                            Methods.ExecNonQuery(Query111);
                                            return;
                                        }

                                        arrSheetCheckVal[sheetId] = CapVal;
                                        Query1 += " ('" + Period + "','" + file_name + "', " + Fund_ID + ", " + sheetId + ", " + CapVal + ", " + CostVal + ", " + AppliedVal + ", " + PercVal + ",0), ";
                                    }
                                    else
                                    {
                                        Query = @"INSERT INTO FundProcessErrors
                         (FundId, SheetId, nRow, nColumn, FileName, Error)
VALUES        (" + Fund_ID + ", " + sheetId + ", " + k + ", " + valColumn + ", '" + fileName + "', N' נתונים שגויים - " + rows[k][valColumn] + " " + rows[k][valColumn + 1]
 + " " + rows[k][valColumn + 2] + " " + rows[k][valColumn + 3] + " " + sheet_name + " ')";
                                        Methods.ExecNonQuery(Query);
                                     if(!(rows[k][valColumn].Trim() =="" && rows[k][valColumn].Trim() ==""))   return;

                                    }
                                }
                                else
                                {
                                    Query = @"INSERT INTO FundProcessErrors
                         (FileName, Error)
VALUES        ('" + fileName + "', N' שם הגלעון שגוי - " + curSheet + "')";
                                    Methods.ExecNonQuery(Query);
                                    Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_ID + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + file_name +
"'," + Fund_ID + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "'שים לב! לקובץ נוסף גיליון'" +
",  N'אין לבצע כל שינוי במבנה הדוח - שם גיליון \"" + curSheet + "\" מיותר')";
                                    Methods.ExecNonQuery(Query111);
                                    return;

                                    int kkkk = 1;
                                }
                               
                            }
                            Methods.ExecNonQuery("delete from tHist_HoldingDataMovSum where Period='" + Period + "' and Fund_ID= " + Fund_ID);
                            Query1 = Query1.Substring(0, Query1.Length - 2);
                             Methods.ExecNonQuery(Query1);

                        
                            //מזומנים
                            //ניירות ערך סחירים
                            //ניירות ערך לא סחירים
                            //לפי עלות מתואמת
                            //סה"כ סכום נכסי replace '' "
                            //ט.%השקעה

                            //
                            #endregion
                        }
                        else  
                        {
                            int rowTotal = 0, rowIsrael = 0, rowAbroad = 0, Abroad=0;
                            if (checkHeader(Fund_ID, sheet_name, sheetId, rows, fieldArray, file_name,
                                             ReportDate, regNumber, regName, fundName, fund_type_id, file_version,
                                out firstRow, out headerRow, out firstColumn, out lastColumn, out rowTotal, out rowIsrael, out rowAbroad))
                            {
                                if (!isFirstSheetProcess)
                                {
                                    if (!checkFundData(Fund_ID, sheet_name, sheetId, rows, firstRow, firstColumn, headerRow,
                                         ReportDate, regNumber, regName, fundName, fund_type_id, file_name, file_version))
                                        isPass = false;
                                    isFirstSheetProcess = true;
                                }

                                string startQuery1 = @"INSERT INTO tHist_HoldingDataMov
                                             (Type_ClientMov, Period, ReportDate, fund_id, sheet_id,  sheet_name_orig, 
nn_title, reg_number, fund_type, file_version, file_name, ProcessLevel, Path, IsIdentified, IsTraded, IsBondShare, nn,  abroad";
                                for (int i1 = 0; i1 <= lastColumn - firstColumn; i1++) startQuery1 += ", " + fieldArray[i1].fName;
                                startQuery1 += " ) VALUES ";
                                string startQueryValues = " (2, '" + Period + "', '" + ReportDate.ToString("yyyy-MM-dd") + "', " + Fund_ID + ", " + sheetId + ", N'" + sheet_name +
                                    "', " + headerRow + ", " + regNumber + ", '" + fund_type_id + "', " + file_version + ", '" + filePath.Substring(filePath.LastIndexOf("\\") + 1) +
                                    "', 0, '" + filePath + "', 0";
                                string Query3 = @"SELECT        TradeID, BondShareID
FROM            tRef_Sheets
WHERE        (sheet_id = 1)";
                                DataTable dtTB = Methods.FillTable(Query3);
                                startQueryValues += ", " + dtTB.Rows[0][0].ToString() + ", " + dtTB.Rows[0][1].ToString();
                                string endQueryValues = "";
                                endQuery = "";
                                int emptyCount = 0;
                                for (int ii = rowTotal; ii < rows.Count; ii++)
                                {
                                    if (rows[ii][firstColumn].IndexOf("בעל ענין") > -1 || rows[ii][firstColumn].IndexOf("**") != -1) break;
                                    if (rows[ii][firstColumn].IndexOf("בעל עניין") > -1 || rows[ii][firstColumn].IndexOf("**") != -1) break;
                                    if (rows[ii][firstColumn].Trim() == "")
                                    {
                                        emptyCount++;
                                        continue;
                                    }
                                    else emptyCount = 0;
                                    if (emptyCount > 5) break;
                                    if (ii == rowTotal) Abroad = 0;
                                    else if (ii == rowIsrael) Abroad = 10;
                                    else if (ii == rowAbroad && ii != rows.Count - 1) Abroad = 20;
                                    else if (rows[ii][firstColumn].Trim().IndexOf("סה\"כ") == 0)
                                    {
                                        if (ii < rowAbroad) Abroad = 1000;
                                        else Abroad = 2000;
                                    }
                                    else if (sheetId != 21 && sheetId != 23 && sheetId != 30 && rows[ii][firstColumn + 1].Trim() == "") Abroad = 1000;
                                    else if (sheetId == 21  && rows[ii][firstColumn + 2].Trim() == "") Abroad = 1000;
                                    else if (ii < rowAbroad && ii > rowIsrael) Abroad = 1;
                                    else if (ii > rowAbroad) Abroad = 2;
                                    else Abroad = 1001;
                                    endQueryValues = ", " + ii + ", " + Abroad;
                                    for (int kk = firstColumn; kk <= lastColumn; kk++)
                                    {
                                        if (fieldArray[kk - firstColumn].fName.IndexOf("date") > 0 && rows[ii][kk].Trim() != "" && rows[ii][kk].Trim() != "-")
                                        {
                                            string curDate = rows[ii][kk].Trim();
                                            int curPos = curDate.IndexOf("-");
                                            if (curPos == 4) endQueryValues += ", '" + curDate + "'";
                                            else
                                            {
                                                if (curDate.Length > 10) curDate = curDate.Replace(" 00:00:00", "");
                                                string[] dateArr = curDate.Split(new char[] { '/' });
                                                if (dateArr.Length == 3 && curDate.Length < 11)
                                                {
                                                    string curYer = dateArr[2];
                                                    if (curYer.Length == 2) curYer = "20" + curYer;
                                                    string curMonth = dateArr[1];
                                                    if (int.Parse(curYer) < 1950 || int.Parse(curMonth) > 12) endQueryValues += ", null";
                                                    else endQueryValues += ", '" + curYer + "-" + dateArr[1] + "-" + dateArr[0] + "'";
                                                }
                                                else
                                                {
                                                    Query = @"INSERT INTO FundProcessErrors
                         (FundId, SheetId, nRow, nColumn, FileName, Error)
VALUES        (" + Fund_ID + ", " + sheetId + ", " + ii + ", " + kk + ", '" + fileName + "', N' date  שגוי - " + rows[ii][kk] + " " + sheet_name + "')";


                                                    Methods.ExecNonQuery(Query);
                                                    endQueryValues += ", null";
                                                }
                                            }

                                            int ooo = 0;
                                        }
                                        else if (fieldArray[kk - firstColumn].fType == "real")
                                        {
                                            if (rows[ii][kk].Trim() == "" || rows[ii][kk].Trim() == "-") endQueryValues += ", null";
                                            else
                                            {
                                                bool isTrue = float.TryParse(rows[ii][kk].Replace("%", ""), out realVal);
                                                if (isTrue) endQueryValues += ", " + realVal;
                                                else
                                                {
                                                    endQueryValues += ", null";
                                                    Query = @"INSERT INTO FundProcessErrors
                         (FundId, SheetId, nRow, nColumn, FileName, Error)
VALUES        (" + Fund_ID + ", " + sheetId + ", " + ii + ", " + kk + ", '" + fileName + "', N' real  שגוי - " + rows[ii][kk] + " " + sheet_name + "')";
                                                    Methods.ExecNonQuery(Query);
                                                }
                                            }
                                        }
                                        else if (fieldArray[kk - firstColumn].fType == "float")
                                        {
                                            if (rows[ii][kk].Trim() == "" || rows[ii][kk].Trim() == "-") endQueryValues += ", null";
                                            else
                                            {
                                                bool isTrue = double.TryParse(rows[ii][kk].Replace("%", ""), out floatVal);
                                                if (isTrue) endQueryValues += ", " + floatVal;
                                                else
                                                {
                                                    endQueryValues += ", null";
                                                    Query = @"INSERT INTO FundProcessErrors
                         (FundId, SheetId, nRow, nColumn, FileName, Error)
VALUES        (" + Fund_ID + ", " + sheetId + ", " + ii + ", " + kk + ", '" + fileName + "', N' float  שגוי - " + rows[ii][kk] + " " + sheet_name + "')";
                                                    Methods.ExecNonQuery(Query);

                                                }
                                            }
                                        }
                                        else
                                        {
                                            if (rows[ii][kk].IndexOf("N/A") != -1 || rows[ii][kk] == "-") endQueryValues += ", null";
                                            else endQueryValues += ", '" + rows[ii][kk].Replace("'", "''").Trim() + "'";
                                        }
                                    }
                                    endQuery = startQueryValues + endQueryValues + ") ";
                                    Query5 = startQuery1 + endQuery;
                                    Methods.ExecNonQuery(Query5);
                                }
                                // endQuery = endQuery.Substring(0, endQuery.Length - 2);
                                //23 no sec number זכויות מקרקעין
                                // 30	השקעה בחברות מוחזקות
                                //25	יתרת התחייבות להשקעה
                                //
                                //  Methods.ExecNonQuery(startQuery1 + endQuery);
                                //(,,,,,,,,,,,,,,,,,,)
                            }
                            else
                            {
                                if (sheetId != 25) isPass = false;
                            }
                        }
                        // File.Copy(filePath, dirPath + @"\Processed\" + fileName1, true);

                        //ExcelSheet sheet = new ExcelSheet();
                        //sheet.Rows = rows;
                        //sheet.Name = worksheet.Name;
                        //sheets.Add(sheet);
                    }
                    for (int k = 1; k < 31; k++)
                    {
                        if (k >= 26 && k <= 29) continue;
                        if (arrSheetCheckVal[k] != 0 && arrSheetCheck[k] == 0)
                        {
                            string Query2 = @"INSERT INTO FundProcessErrors
                         (FileName, SheetId, Error)
VALUES        ('" + fileName + "', " + k + ", N' גלעון לא נמצא')";
                            Methods.ExecNonQuery(Query2);
                            Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + fund_id + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + fileName +
"'," + fund_id + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "'שים לב! גיליון חסר'" + ", N'גיליון \"" + sheetList[k] + "\" חסר')";
                            Methods.ExecNonQuery(Query111);
                            isPass = false;
                        }
                    }
                }
                catch (Exception ex)
                {
                    // File.Copy(filePath, dirPath + @"\Problems\" + fileName1, true);
                    int iiii = 0;
                    string Query7 = @"INSERT INTO FundProcessErrors
                         (FileName, Error)
VALUES        ('" + fileName + "', N' שגיה - " + Query5.Replace("'","''") + " -- " + ex.ToString().Replace("'", "''") + " " + "')";
                    Methods.ExecNonQuery(Query7);
                    sw.WriteLine(filePath);
                    sw.WriteLine(ex.ToString());
                }

    
                string Query8 = @"exec UpdateFundData " + Fund_ID + ", '" + ReportDate.ToString("yyyy-MM-dd") + "'";
                Methods.ExecNonQuery(Query8);
                Methods.ExecNonQuery("exec phist_CheckAll  " + Fund_ID + ", " + regNumber + ", '" + ReportDate.ToString("yyyy-MM-dd") + "', '" + fund_type_id + "'");
                if (isPass)
                {
                    Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + fund_id + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + fileName +
"'," + fund_id + "," + file_version + ", 'נקלט בהצלחה'  ,''," + "''" + ", 'נקלט בהצלחה (טרם נבדקה תקינות הקובץ)')";
                    Methods.ExecNonQuery(Query111);
                }
            }
            catch (Exception ex)
            {
                string Query17 = @"INSERT INTO FundProcessErrors
                         (FileName, FundId, Error)
VALUES        ('" + fileName + "', " + fund_id + ", N' שגיה -  " + ex.ToString().Replace("'", "''") + " " + "')";
                Methods.ExecNonQuery(Query17);
                //File.Copy(filePath, dirPath + @"\Problems\" + fileName1, true);
                int fff = 0;
                sw.WriteLine(filePath);
                sw.WriteLine(ex.ToString());
            }
        }
        static bool checkFundData(string Fund_ID, string sheet_name, int sheetId, List<string[]> rows, int firstRow, int firstColumn, int headerRow,
     DateTime ReportDate, int regNumber, string regName, string fundName, string fund_type_id, string file_name, int file_version)
        {
            bool isP = true;
            string Query = "";
            #region  --Check Date
            bool isErrorFound = false;
            bool isFound = false;
            for (int i = 0; i < headerRow; i++)
            {
                if (rows[i][firstColumn].IndexOf("תאריך הדיווח") != -1)
                {
                    isFound = true;
                    DateTime SheetDate;
                    if (rows[i][firstColumn + 1]=="")
                    {
                        Query = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_ID + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
        ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + file_name +
        "'," + Fund_ID + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + ", " + "N'שים לב! המידע המנהלי בקובץ הדיווח אינו תקין'" +
        ",  N'בגיליון הראשון \"סכום נכסי הקרן\" או בגיליון אחר לא צוין תאריך דיווח')";
                        Methods.ExecNonQuery(Query);
                        isErrorFound = true;
                        isP = false;
                        break;
                    }
                    if (!DateTime.TryParse(rows[i][firstColumn + 1], out SheetDate))
                    {
                        Query = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_ID + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
        ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + file_name +
        "'," + Fund_ID + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," +
        "N'שים לב! המידע המנהלי בקובץ הדיווח אינו תקין'" +
        ",  N'בגיליון הראשון \"סכום נכסי הקרן\" או בגיליון אחר תאריך דיווח אינו תקין')";
                        Methods.ExecNonQuery(Query);
                        isP = false;
                        isErrorFound = true;
                    }
                    if (SheetDate != ReportDate && !isErrorFound)
                    {
                        Query = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_ID + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
        ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + file_name +
        "'," + Fund_ID + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "N'שים לב! המידע המנהלי בקובץ הדיווח אינו תקין'" +
        ",  N'בגיליון הראשון \"סכום נכסי הקרן\" או בגיליון אחר תאריך דיווח אינו תקין')";
                        Methods.ExecNonQuery(Query);
                        isP = false;
                        isErrorFound = true;
                    }
                    break;
                }

            }
            if (!isFound && !isErrorFound)
            {
                Query = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_ID + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + file_name +
"'," + Fund_ID + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + ", " + "N'שים לב! המידע המנהלי בקובץ הדיווח אינו תקין'" +
",  N'בגיליון הראשון \"סכום נכסי הקרן\" או בגיליון אחר לא צוין תאריך דיווח')";
                Methods.ExecNonQuery(Query);
                isP = false;
                isErrorFound = true;
            }
            #endregion
            #region  --Check Manager Name
            isFound = false;
            isErrorFound = false;
            for (int i = 0; i < headerRow; i++)
            {
                if (rows[i][firstColumn].IndexOf("החברה המדווחת") != -1)
                {
                    isFound = true;
                    string SheetManager = rows[i][firstColumn + 1].Trim();
                    if (SheetManager == "" && !isErrorFound)
                    {
                        Query = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_ID + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
        ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + file_name +
        "'," + Fund_ID + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," +
        "N'שים לב! המידע המנהלי בקובץ הדיווח אינו תקין'" +
        ",  N'בגיליון הראשון \"סכום נכסי הקרן\" או בגיליון אחר לא צוין שם חברה מנהלת')";
                        Methods.ExecNonQuery(Query);
                        isP = false;
                        isErrorFound = true;
                    }
                    break;
                }

            }
            if (!isFound && !isErrorFound)
            {
                Query = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_ID + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + file_name +
"'," + Fund_ID + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + ", " + "N'שים לב! המידע המנהלי בקובץ הדיווח אינו תקין'" +
",  N'בגיליון הראשון \"סכום נכסי הקרן\" או בגיליון אחר לא צוין שם חברה מנהלת')";
                Methods.ExecNonQuery(Query);
                isP = false;
                isErrorFound = true;
            }
            #endregion
            return isP;
        }

        static bool checkHeader(string Fund_ID, string sheet_name, int sheet_id, List<string[]> rows, FieldParameters[] fieldArray, string file_name,
             DateTime ReportDate, int regNumber, string regName, string fundName, string fund_type_id, int file_version,
           out int firstRow ,out int headerRow  , out int firstColumn  , out int lastColumn, out int rowTotal, out int rowIsrael, out int rowAbroad)
        {
            firstRow = 0; headerRow = 0; firstColumn = 0; lastColumn = 0;
            rowTotal = 0; rowIsrael = 0; rowAbroad = 0;
            string Query111 = "";
            int fId = 1;
            if (sheet_id == 23) fId = 25;
            else if (sheet_id == 21) fId = 14;
            else if (sheet_id == 30) fId = 7;

            //            --תאריך שערוך  23
            //-- 21 קונסורציום
            //-- 30 מספר מנפיק
            //-- 25 סכום ההתחייבות don't process
            string curKey = "";
            int lastRow = 15;
            if (rows.Count < lastRow) lastRow = rows.Count;
            if(lastRow<5)
            {
                string Query2 = @"INSERT INTO FundProcessErrors
                         (FundId, SheetId, FileName, Error)
VALUES        (" + Fund_ID + ", " + sheet_id + ",  '" + file_name + "', N' Last Row " + lastRow + " כותרת לא נמצא')";
                Methods.ExecNonQuery(Query2);
                Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_ID + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + file_name +
"'," + Fund_ID + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "'שים לב! קיים גיליון עם שם שגוי'" +
",  N'שם גיליון " + sheet_name + " אינו תקין')";
                Methods.ExecNonQuery(Query111);
                return false;
            }
            bool isFound = false;
            int maxRow = 15;
            if (maxRow > rows.Count) maxRow = rows.Count;
            int maxColumn = 4;
            if (maxColumn > rows[0].Length) maxColumn = rows[0].Length;
            for (int i = 4; i < maxRow; i++)
            {
                for (int j = 1; j < maxColumn; j++)
                {
                    curKey = rows[i][j];
                    if (headerDic.ContainsKey(curKey) && headerDic[curKey] == fId)
                    {
                        headerRow = i;
                        firstColumn = j - 1;
                        isFound = true;
                        break;
                    }
                }
                if (isFound) break;
            }
            if (!isFound)
            {
                string Query2 = @"INSERT INTO FundProcessErrors
                         (FundId, SheetId, FileName, Error)
VALUES        (" + Fund_ID + ", " + sheet_id + ",  '" + file_name + "', N' כותרת לא נמצא')";
                Methods.ExecNonQuery(Query2);
                if (sheet_id != 25)
                {
                    Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_ID + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
    ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + file_name +
    "'," + Fund_ID + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "''" + ",  N'חסר כותרת - " + sheet_name + "')";
                 //   Methods.ExecNonQuery(Query111);
                }
                return false;
            }
            //   fieldArray[0] = "issuer_security_name";
            fieldArray[0] = headerList[2];
            //fieldArray[0].fId = headerList[2].fId;
            //fieldArray[0].fName = headerList[2].fName;
            //fieldArray[0].fType = headerList[2].fType;
            //fieldArray[0].fHebName = headerList[2].fHebName;

            for (int i=1;i<30;i++)
            {
                if (i + firstColumn  >= rows[headerRow].Length || rows[headerRow][i + firstColumn] == "")
                {
                    lastColumn = i + firstColumn - 1;
                    break;
                }
                curKey = rows[headerRow][i + firstColumn].Replace("*","").Trim();
                if (headerDic.ContainsKey(curKey))
                {
                    fieldArray[i] = headerList[headerDic[curKey]];
                    //fieldArray[i].fId = headerList[headerDic[curKey]].fId;
                    //fieldArray[i].fName = headerList[headerDic[curKey]].fName;
                    //fieldArray[i].fType = headerList[headerDic[curKey]].fType;
                    //fieldArray[i].fHebName = headerList[headerDic[curKey]].fHebName;
                }
                else if (sheet_id != 25)
                {
                    string Query2 = @"INSERT INTO FundProcessErrors
                         (FundId, SheetId, nRow, nColumn, FileName, Error)
VALUES        (" + Fund_ID + ", " + sheet_id + ", " + headerRow + ", " + (i + firstColumn) + ", '" + file_name + "', N' כותרת שגוי - " + rows[headerRow][i + firstColumn] + "')";
                    Methods.ExecNonQuery(Query2);
                    Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_ID + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
    ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + file_name +
    "'," + Fund_ID + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "'שים לב! הכותרת של אחת העמודות אינה תקינה'" +
    ", N'כותרת עמודה \"" + rows[headerRow][i + firstColumn] + "\" אינה תקינה בגיליון \"" + sheet_name + "\"')";
                    Methods.ExecNonQuery(Query111);
                   // return false;
                }
            }
            firstRow = headerRow + 1;
            if (!checkFields(Fund_ID, sheet_id, sheet_name, fieldArray, file_name,
                ReportDate, regNumber, regName, fundName, fund_type_id, file_name, file_version)) return false;
            if (!checkIsraelAbroad(Fund_ID, sheet_id, rows, firstRow, firstColumn, file_name,
             ReportDate, regNumber, regName, fundName, fund_type_id, file_version, sheet_name, Fund_ID,
                out rowTotal, out rowIsrael, out rowAbroad)) return false;
            return true;
        }
        static bool checkIsraelAbroad(string Fund_id, int sheet_id, List<string[]> rows, int firstRow, int firstColumn, string file_name,
            DateTime ReportDate, int regNumber, string regName, string fundName, string fund_type_id, int file_version, string sheet_name, string Fund_ID,
            out int rowTotal, out int rowIsrael, out int rowAbroad)
        {
            // Total
            //if (Fund_id == "1192" && sheet_id == 24)
            //{
            //    int aaaa = 0;
            //}
            rowTotal = 0;rowIsrael = 0;rowAbroad = 0;
            string Query111 = "";
            bool isFound = false;
            int rowMax = firstRow + 10;
            if (rowMax > rows.Count) rowMax = rows.Count;
            for (int i = firstRow; i < rowMax; i++)
            {
                if ((rows[i][firstColumn].Length >= 4 && rows[i][firstColumn].Substring(0, 4) == "סה\"כ" && rows[i][firstColumn].Substring(5).Trim() == sheetListSum[sheet_id])
                    || (rows[i][firstColumn].Length >= 10 && rows[i][firstColumn].Substring(6, 4) == "סה\"כ" && rows[i][firstColumn].Substring(11).Trim() == sheetListSum[sheet_id]))
                {
                    isFound = true;
                    rowTotal = i;
                    break;
                }
            }
            if (!isFound)
            {
                string Query2 = @"INSERT INTO FundProcessErrors
                         (FundId, SheetId,  FileName, Error)
VALUES        (" + Fund_id + ", " + sheet_id + ", '" + file_name + "', N' סהכ לא נמצא')";
                Methods.ExecNonQuery(Query2);
//                Query111 = @"INSERT INTO tHist_CheckRep
//                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
//VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_ID + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
//ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + file_name +
//"'," + Fund_ID + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "'שים לב! המלל: \"סה\"כ " + sheet_name + "\" לא תקין'" +
//", N'המלל אינו תואם למבנה הדוח')";
                Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_ID + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + file_name +
"'," + Fund_ID + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "'שים לב! המלל: \"סה\"כ " + sheet_name + "\" לא תקין'" +
",  N'המלל שצוין בשדה זה  אינו תואם למלל שצוין בקובץ הדיווח בהתאם לקודקס (יש לבדוק בגליון סחיר ולא סחיר)')";
                Methods.ExecNonQuery(Query111);
                return false;
            }
            isFound = false;
             rowMax = rowTotal + 10;
            if (rowMax > rows.Count) rowMax = rows.Count;
            for (int i = rowTotal +1 ; i < rowMax; i++)
            {
                if (rows[i][firstColumn].Length >= 8 && rows[i][firstColumn].Trim().Substring(0, 4) == "סה\"כ" && (rows[i][firstColumn].IndexOf("ישראל") >0 || rows[i][firstColumn].IndexOf("ארץ") > 0))
                {
                    isFound = true;
                    rowIsrael = i;
                    break;
                }
            }
            if (!isFound)
            {
                for (int i = rowTotal + 1; i < rowMax; i++)
                {
                    if (rows[i][firstColumn].Length <10 &&  (rows[i][firstColumn].IndexOf("ישראל") > 0 || rows[i][firstColumn].IndexOf("ארץ") > 0))
                    {
                        isFound = true;
                        rowIsrael = i;
                        break;
                    }
                }
                if (!isFound)
                {
                    string Query2 = @"INSERT INTO FundProcessErrors
                         (FundId, SheetId,  FileName, Error)
VALUES        (" + Fund_id + ", " + sheet_id + ", '" + file_name + "', N' סהכ ישראל לא נמצא')";
                    Methods.ExecNonQuery(Query2);
                    Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_ID + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
    ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + file_name +
    "'," + Fund_ID + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "''" + ", N'חסר סה\"כ ישראל - " + sheet_name + "')";
                   // Methods.ExecNonQuery(Query111);
                    isFound = false;
                    rowIsrael = rowTotal;
                }
               // return false;
            }
            isFound = false;
            for (int i = rowIsrael + 1; i < rows.Count; i++)
            {
                if (rows[i][firstColumn].Trim().Length >= 8 && rows[i][firstColumn].Trim().Substring(0, 4) == "סה\"כ" && rows[i][firstColumn].IndexOf("חו\"ל") > 0 && rows[i][firstColumn].IndexOf("מדד") == -1)
                {
                    isFound = true;
                    rowAbroad = i;
                    break;
                }
            }
            if (!isFound)
            {
                for (int i = rowIsrael + 1; i < rows.Count; i++)
                {
                    if (rows[i][firstColumn].Trim().Length < 10  && rows[i][firstColumn].IndexOf("חו\"ל") > 0)
                    {
                        isFound = true;
                        rowAbroad = i;
                        break;
                    }
                }
                if (!isFound)
                {
                    string Query2 = @"INSERT INTO FundProcessErrors
                         (FundId, SheetId,  FileName, Error)
VALUES        (" + Fund_id + ", " + sheet_id + ", '" + file_name + "', N' סהכ חול לא נמצא')";
                    Methods.ExecNonQuery(Query2);
                    Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_ID + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
    ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + file_name +
    "'," + Fund_ID + "," + file_version + ", 'נכשל בקליטה'  ," + "3" + "," + "''" + ", N'חסר  סה\"כ חול - " + sheet_name + "')";
                 //   Methods.ExecNonQuery(Query111);
                    isFound = false;
                    rowAbroad = rows.Count;
                }
               // return false;
            }
            return true;
        }
        static bool checkFields(string Fund_id, int sheet_id, string sheet_name, FieldParameters[] fieldArray, string file_name,
            DateTime ReportDate, int regNumber, string regName, string fundName, string fund_type_id, string filePath, int Version_id)
        {
            string fields="";
            if (sheet_id == 1)
            {
                //    int Pos = Array.FindIndex(fieldArray, row => row.fName == "xyz"); ;
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "security_number") == -1) fields += "security_number ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "currency_type") == -1) fields += "currency_type ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "market_cap_orig") == -1) fields += "market_cap_orig ";
            }
            else if (sheet_id >= 2 && sheet_id <= 11)
            {
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "security_number") == -1) fields += "security_number ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "issuer_security_name") == -1) fields += "issuer_security_name ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "currency_type") == -1) fields += "currency_type ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "nominal_value") == -1) fields += "nominal_value ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "rate_orig") == -1) fields += "rate_orig ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "market_cap_orig") == -1) fields += "market_cap_orig ";
                if (sheet_id != 10)
                {
                    if (Array.FindIndex(fieldArray, row => row != null && row.fName == "cost_orig") == -1) fields += "cost_orig ";
                    if (Array.FindIndex(fieldArray, row => row != null && row.fName == "applied_report_orig") == -1) fields += "applied_report_orig ";
                }
            }
            else if (sheet_id >= 12 && sheet_id <= 20)
            {
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "security_number") == -1) fields += "security_number ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "issuer_security_name") == -1) fields += "issuer_security_name ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "currency_type") == -1) fields += "currency_type ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "nominal_value") == -1) fields += "nominal_value ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "rate_orig") == -1) fields += "rate_orig ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "market_cap_orig") == -1) fields += "market_cap_orig ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "cost_orig") == -1) fields += "cost_orig ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "applied_report_orig") == -1) fields += "applied_report_orig ";
            }
            else if (sheet_id >= 21 && sheet_id <= 22)
            {
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "security_number") == -1) fields += "security_number ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "issuer_number") == -1) fields += "issuer_number ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "market_cap_orig") == -1) fields += "market_cap_orig ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "cost_orig") == -1) fields += "cost_orig ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "applied_report_orig") == -1) fields += "applied_report_orig ";
            }
            else if (sheet_id == 23)
            {
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "market_cap_orig") == -1) fields += "market_cap_orig ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "cost_orig") == -1) fields += "cost_orig ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "applied_report_orig") == -1) fields += "applied_report_orig ";
            }
            else if (sheet_id == 24 || sheet_id == 30)
            {
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "market_cap_orig") == -1) fields += "market_cap_orig ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "cost_orig") == -1) fields += "cost_orig ";
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "applied_report_orig") == -1) fields += "applied_report_orig ";
            }
            else if (sheet_id >= 26 && sheet_id <= 28)
            {
                if (Array.FindIndex(fieldArray, row => row != null && row.fName == "market_cap_orig") == -1) fields += "market_cap_orig ";
            }

            // if (sheet_id == 1)
            // {
            // //    int Pos = Array.FindIndex(fieldArray, row => row.fName == "xyz"); ;
            //     if (Array.IndexOf(fieldArray, "security_number") == -1) fields += "security_number ";
            //     if (Array.IndexOf(fieldArray, "currency_type") == -1) fields += "currency_type ";
            //     if (Array.IndexOf(fieldArray, "market_cap_orig") == -1) fields += "market_cap_orig ";
            // }
            // else if (sheet_id >=2 && sheet_id<=11)
            // {
            //     if( Array.IndexOf(fieldArray, "security_number")==-1) fields+= "security_number ";
            //     if (Array.IndexOf(fieldArray, "issuer_security_name") == -1) fields += "issuer_security_name ";
            //     if (Array.IndexOf(fieldArray, "currency_type") == -1) fields += "currency_type ";
            //     if (Array.IndexOf(fieldArray, "nominal_value") == -1) fields += "nominal_value ";
            //     if (Array.IndexOf(fieldArray, "rate_orig") == -1) fields += "rate_orig ";
            //     if (Array.IndexOf(fieldArray, "market_cap_orig") == -1) fields += "market_cap_orig ";
            // }
            //else if (sheet_id >= 12 && sheet_id <= 20)
            // {
            //     if (Array.IndexOf(fieldArray, "security_number") == -1) fields += "security_number ";
            //     if (Array.IndexOf(fieldArray, "issuer_security_name") == -1) fields += "issuer_security_name ";
            //     if (Array.IndexOf(fieldArray, "currency_type") == -1) fields += "currency_type ";
            //     if (Array.IndexOf(fieldArray, "nominal_value") == -1) fields += "nominal_value ";
            //     if (Array.IndexOf(fieldArray, "rate_orig") == -1) fields += "rate_orig ";
            //     if (Array.IndexOf(fieldArray, "market_cap_orig") == -1) fields += "market_cap_orig ";
            // }
            // else if (sheet_id >= 21 && sheet_id <= 22)
            // {
            //     if (Array.IndexOf(fieldArray, "security_number") == -1) fields += "security_number ";
            //     if (Array.IndexOf(fieldArray, "issuer_number") == -1) fields += "issuer_number ";
            //     if (Array.IndexOf(fieldArray, "market_cap_orig") == -1) fields += "market_cap_orig ";
            // }
            // else if (sheet_id ==23)
            // {
            //     if (Array.IndexOf(fieldArray, "market_cap_orig") == -1) fields += "market_cap_orig ";
            // }
            // else if (sheet_id == 24 || sheet_id == 30)
            // {
            //     if (Array.IndexOf(fieldArray, "market_cap_orig") == -1) fields += "market_cap_orig ";
            // }
            // else if (sheet_id >= 26 && sheet_id <= 28)
            // {
            //     if (Array.IndexOf(fieldArray, "market_cap_orig") == -1) fields += "market_cap_orig ";
            // }
            if (fields !="")
            {
                string Query2 = @"INSERT INTO FundProcessErrors
                         (FundId, SheetId, FileName, Error)
VALUES        (" + Fund_id + ", " + sheet_id + ", '" + file_name + "', N' כותרות העמודות לא נמצאים -   " + sheet_name + " - " + fields + "')";
                Methods.ExecNonQuery(Query2);
                string[] arrFields = fields.Split(' ');
                for (int i = 0; i < arrFields.Length; i++)
                {
                    string fieldName = arrFields[i];
                    int curPos1 = Array.FindIndex(headerList, row => row != null && row.fName == fieldName);
                    string Query111 = @"INSERT INTO tHist_CheckRep
                         (report_date, reg_number, reg_name, fund_id, fund_name, fund_type, year, quarter, file_name, fund_base, file_version, status, err_id, err_type, err_descr)
VALUES('" + ReportDate.ToString("yyyy-MM-dd") + "'," + regNumber + ",'" + regName.Replace("'", "''") + "'," + Fund_id + ",'" + fundName.Replace("'", "''") + "','" + fund_type_id + "'," +
    ReportDate.Year + "," + (ReportDate.Month / 3) + ",'" + filePath.Substring(filePath.LastIndexOf(@"\") + 1) +
    "'," + Fund_id + "," + Version_id + ", 'נכשל בקליטה'  ," + "3" + "," + "'שים לב! הכותרת של אחת העמודות חסרה'" + ", 'כותרת עמודה \"" +
    headerList[curPos1].fHebName + "\" חסרה בגיליון \"" + sheet_name + "\"')";
                    Methods.ExecNonQuery(Query111);
                }
                return false;
            }

            return true;
        }
        static bool checkSumValues(string Cap, string Cost, string Applied, string Perc, out double CapVal, out double CostVal, out double AppliedVal, out float PercVal )
        {
            CapVal = 0;
            PercVal = 0;
            CostVal = 0;
            AppliedVal = 0;
            if (Cap == "-" || Cap.Trim()=="") Cap = "0";
            bool isVal = double.TryParse(Cap, out CapVal);
            if(!isVal)
            {
                CapVal = 0;
                return false;
            }
            if (Cost == "-" || Cost.Trim() == "") Cost = "0";
            isVal = double.TryParse(Cost, out CostVal);
            if (!isVal)
            {
                CostVal = 0;
                return false;
            }
            if (Applied == "-" || Applied.Trim() == "") Applied = "0";
            isVal = double.TryParse(Applied, out AppliedVal);
            if (!isVal)
            {
                AppliedVal = 0;
                return false;
            }
            if (Perc == "-" || Perc.Trim() == "") Perc = "0";
            isVal = float.TryParse(Perc.Replace("%",""), out PercVal);
            if (!isVal)
            {
                PercVal = 0;
                return false;
            }
            return true;
        }
        static int TransformSheetId(int sheetId)
        {
            if (sheetId >= 2 && sheetId <= 5) sheetId += 10;
            if (sheetId >= 8 && sheetId <= 11) sheetId += 9;
            return sheetId;
        }
    }
}
