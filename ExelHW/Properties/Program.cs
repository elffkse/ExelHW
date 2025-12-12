using System;
using System.Linq;
using System.Text;
using System.IO;
public class ExelHW
{
    //genel kullandığım değişkenler ve sabitler
    const int rowMax = 15;
    const int colMax = 10;

    const int assignNull = 0;
    const int assignInt = 1;
    const int assignStr = 2;

    static int CurrentRowCount = 8;
    static int CurrentColumnCount = 5;
    static string ColumnLabels = "ABCDEFGHIJ";

    static int[,] CellDataTypes = new int[rowMax, colMax];
    static string[,] CellContent = new string[rowMax, colMax];

    //komutları kgeçmişi tutmak istenmiyordu. daha temiz olması adına ekledim
    const int MAX_HISTORY = 6; 
    static string[] CommandHistory = new string[MAX_HISTORY];
    static int historyCount = 0;

    static readonly string[] AvailableCommands = {
        "AssignValue(A1, type, value)", "ClearCell(E8)", "ClearAll",
        "AddRow(5, up/down)", "AddColumn(C, left/right)", "Copy(A1, B1)", "X(A1, B1)",
        "CopyColumn(A, B)", "XColumn(A, B)", "CopyRow(1, 2)", "XRow(1, 2)",
        "*(A, B, OUT)", "+(A, B, C, low/up)", "/(A, B, OUT)", "-(A, B, OUT)", "#(A, B, OUT)" 
    };

    // kendi parse fonksiyonum 
    static long manualParse(string txt)
    {
        if (string.IsNullOrEmpty(txt))
            return 0;

        long number = 0;
        int sign = 1;
        int start = 0;

        if (txt[0] == '-')
        {
            sign = -1;
            start = 1;
        }

        for (int i = start; i < txt.Length; i++)
        {
            // ASCII'den sayıya çevrim
            number = number * 10 + (txt[i] - '0');
        }

        return number * sign;
    }


    //ekranı temizleyip başlatan prosedür
    // “All cells must start empty and unassigned.” bu maddeyi ve Clear()ı sağlamak için ekledim
    static void initializeExcel()
    {
        for (int i = 0; i < rowMax; i++)
        {
            for (int j = 0; j < colMax; j++)
            {
                CellContent[i, j] = "";
                CellDataTypes[i, j] = assignNull;
            }
        }
        for (int i = 0; i < MAX_HISTORY; i++)
        {
            CommandHistory[i] = "";
        }
    }

    //sütun indexini çekip kontrollerini sağladıgım fonksiyonum. kinda manuel parse
    static int GetColIndex(string colChar)
    {
        if (colChar.Length > 1)
        {
            return -1;
        }
        char upperChar = char.ToUpper(colChar[0]);
        int index = ColumnLabels.IndexOf(upperChar);
        if (index >= 0 && index < colMax)
        {
            return index;
        }
        return -1;
    }
    static bool IsStringAnInteger(string value)
    {
        if (value == null || value == "") return false;

        // sayı ise ilk karakter - olabilir
        int i = 0;
        if (value[0] == '-')
        {
            if (value.Length == 1)
                return false;
            i = 1;
        }

        // kalan karakterlerin hepsi rakam olmalı
        for (; i < value.Length; i++)
        {
            if (value[i] < '0' || value[i] > '9')
                return false;
        }

        return true;
    }

    //hücrenin işleme uygunlugunu kontrol ettikten sonra işleme alınması için doluluk gerekiyorsa diye hücre üstünde tekrar kontrol yapan kontrol fonksiyonum
    static bool checkCellValidity(int[] indices, bool checkAssigned = false)
    {
        if (indices == null || indices[0] >= CurrentRowCount || indices[1] >= CurrentColumnCount)
        {
            Console.WriteLine("Illegal operation! Cell is out of current bounds.");
            return false;
        }
        if (checkAssigned && CellDataTypes[indices[0], indices[1]] == assignNull)
        {
            Console.WriteLine("Illegal operation! Unassigned cells cannot be used in arithmetic/string operations.");
            return false;
        }
        return true;
    }


    static int[] ConvertCellPosToIndices(string cellPos)
    {
        if (cellPos.Length < 2)
            return null;

        char colChar = char.ToUpper(cellPos[0]);
        int colIndex = ColumnLabels.IndexOf(colChar);

        string rowString = cellPos.Substring(1);
        int rowIndex = -1;

        if (IsStringAnInteger(rowString))
        {
            long rowNumber = manualParse(rowString);

            if (rowNumber <= 0 || rowNumber > int.MaxValue)
            {
                return null;
            }

            rowIndex = (int)rowNumber - 1;
        }
        else
        {
            return null;
        }

        if (colIndex < 0 || colIndex >= colMax || rowIndex < 0 || rowIndex >= rowMax)
        {
            return null;
        }

        return new int[] { rowIndex, colIndex };
    }

    //verileri dosyaya kaydeden procedürüm
    static void SaveExcelToFile()
    {
        StreamWriter f2 = File.CreateText("spreadsheet.txt");

        f2.WriteLine($"CurrentRowCount={CurrentRowCount}");
        f2.WriteLine($"CurrentColumnCount={CurrentColumnCount}");

        for (int i = 0; i < CurrentRowCount; i++)
        {
            for (int j = 0; j < CurrentColumnCount; j++)
            {
                string cellPos = ColumnLabels[j].ToString() + (i + 1);
                string content = CellContent[i, j];
                int type = CellDataTypes[i, j];

                if (type != assignNull)
                {
                    string typeStr = (type == assignInt) ? "integer" : "string";
                    f2.WriteLine($"AssignValue({cellPos}, {typeStr}, {content})");
                }
            }
        }

        f2.Close();

        Console.WriteLine("Excel içeriği 'spreadsheet.txt' dosyasına kaydedildi.");
    }

    //main döngüme ve read key mantığıma uyumlu arayüz kodum
    static void dinamicUI()
    {
        Console.Clear();
        Console.ForegroundColor = ConsoleColor.DarkGray;
        // sütun başlıklarını yazdırıyorum
        Console.Write("      ");
        for (int j = 0; j < CurrentColumnCount; j++)
        {
            Console.Write($"  {ColumnLabels[j]}     ");
        }
        Console.WriteLine();
        Console.ForegroundColor= ConsoleColor.White;
        // üst çizgiler
        Console.Write("-----");
        for (int j = 0; j < CurrentColumnCount; j++)
        {
            Console.Write("--------");
        }
        Console.WriteLine();
        Console.ForegroundColor=ConsoleColor.DarkGray;
        // hücre içeriklerini yazdırıyorum
        for (int i = 0; i < CurrentRowCount; i++)
        {
            Console.Write($" {i + 1,-2} |");  // satır numarası
            Console.ForegroundColor =ConsoleColor.White;

            for (int j = 0; j < CurrentColumnCount; j++)
            {
                string content = CellContent[i, j];
                string displayValue = content;

                // uzun değerleri kesip "_" koyuyorum
                if (content.Length > 5)
                {
                    displayValue = content.Substring(0, 5) + "_";
                }

                Console.Write($" {displayValue,-6}|");
            }
            Console.ForegroundColor = ConsoleColor.DarkGray;  
            Console.WriteLine();
        }
        Console.ForegroundColor = ConsoleColor.White;
    }

    //temel operatör kodlarım
    static void assignValue(string cellPos, string dataType, string value)
    {
        int[] indices = ConvertCellPosToIndices(cellPos);
        if (indices == null || indices[0] >= CurrentRowCount || indices[1] >= CurrentColumnCount)
        {
            Console.WriteLine("Illegal position assignment! The cell is out of current bounds!");
            return;
        }

        int row = indices[0]; int col = indices[1]; int newType = assignNull; bool isValidAssignment = false;

        if (dataType.ToLower() == "integer")
        {
            if (IsStringAnInteger(value))
            {
                newType = assignInt; isValidAssignment = true;
            }
            else
            {
                Console.WriteLine("Illegal operation! Value is not a valid integer.");
            }
        }
        else if (dataType.ToLower() == "string")
        {
            newType = assignStr;
            isValidAssignment = true;
        }
        else
        {
            Console.WriteLine("Illegal operation! Unknown data type specified.");
        }

        if (isValidAssignment)
        {
            CellContent[row, col] = value;
            CellDataTypes[row, col] = newType;
            Console.WriteLine("Operation is done!");
        }
    }

    static void ClearCell(string cellPos)
    {
        int[] indices = ConvertCellPosToIndices(cellPos);
        if (indices == null || indices[0] >= CurrentRowCount || indices[1] >= CurrentColumnCount)
        {
            Console.WriteLine("Illegal position assignment! The cell is out of current bounds!");
            return;
        }
        CellContent[indices[0], indices[1]] = "";
        CellDataTypes[indices[0], indices[1]] = assignNull;
        Console.WriteLine("Operation is done!");
    }

    static void ClearAll()
    {
        initializeExcel();
        Console.WriteLine("Operation is done!");
    }

    static void AddRow(int rowNo, string direction)
    {
        if (CurrentRowCount >= rowMax)
        {
            Console.WriteLine("Out of bounds exception!");
            return;
        }
        if (rowNo < 1 || rowNo > CurrentRowCount)
        {
            Console.WriteLine("Illegal position assignment!");
            return;
        }

        int targetIndex = rowNo - 1;
        int startIndex = CurrentRowCount - 1;
        int shiftTo = (direction.ToLower() == "up") ? targetIndex : targetIndex + 1;

        for (int i = startIndex; i >= shiftTo; i--)
        {
            if (i < rowMax - 1)
            {
                for (int j = 0; j < CurrentColumnCount; j++)
                {
                    CellContent[i + 1, j] = CellContent[i, j];
                    CellDataTypes[i + 1, j] = CellDataTypes[i, j];
                }
            }
        }
        if (shiftTo < rowMax)
        {
            for (int j = 0; j < CurrentColumnCount; j++)
            {
                CellContent[shiftTo, j] = "";
                CellDataTypes[shiftTo, j] = assignNull;
            }
            CurrentRowCount++;
            Console.WriteLine("Operation is done!");
        }
        else
        {
            Console.WriteLine("Error during row shifting.");
        }
    }

    static void AddColumn(string colChar, string direction)
    {
        if (CurrentColumnCount >= colMax)
        {
            Console.WriteLine("Out of bounds exception! ");
            return;
        }
        int targetIndex = GetColIndex(colChar);

        if (targetIndex == -1 || targetIndex >= CurrentColumnCount)
        {
            Console.WriteLine("Illegal position assignment! ");
            return;
        }

        int startIndex = CurrentColumnCount - 1; int shiftTo = (direction.ToLower() == "left") ? targetIndex : targetIndex + 1;

        for (int j = startIndex; j >= shiftTo; j--)
        {
            if (j < colMax - 1)
            {
                for (int i = 0; i < CurrentRowCount; i++)
                {
                    CellContent[i, j + 1] = CellContent[i, j];
                    CellDataTypes[i, j + 1] = CellDataTypes[i, j];
                }
            }
        }
        if (shiftTo < colMax)
        {
            for (int i = 0; i < CurrentRowCount; i++)
            {
                CellContent[i, shiftTo] = "";
                CellDataTypes[i, shiftTo] = assignNull;
            }
            CurrentColumnCount++;
            Console.WriteLine("Operation is done!");
        }
        else
        {
            Console.WriteLine("Error during column shifting.");
        }
    }

    static void Copy(string cellPos, string outputCell)
    {
        int[] source = ConvertCellPosToIndices(cellPos); int[] destination = ConvertCellPosToIndices(outputCell);
        if (source == null || source[0] >= CurrentRowCount || source[1] >= CurrentColumnCount) 
        {
            Console.WriteLine("Illegal position assignment! Source cell is out of current bounds.");
            return;
        }
        if (destination == null || destination[0] >= CurrentRowCount || destination[1] >= CurrentColumnCount)
        {
            Console.WriteLine("Illegal position assignment! Destination cell is out of current bounds.");
            return;
        }
        CellContent[destination[0], destination[1]] = CellContent[source[0], source[1]];
        CellDataTypes[destination[0], destination[1]] = CellDataTypes[source[0], source[1]];
        Console.WriteLine("Operation is done!");
    }

    static void Cut(string cellPos, string outputCell)
    {
        Copy(cellPos, outputCell);
        int[] source = ConvertCellPosToIndices(cellPos);
        if (source == null) 
            return;
        CellContent[source[0], source[1]] = "";
        CellDataTypes[source[0], source[1]] = assignNull;
    }

    static void CopyColumn(string colNo1, string colNo2)
    {
        int colIndex1 = GetColIndex(colNo1); int colIndex2 = GetColIndex(colNo2);
        if (colIndex1 == -1 || colIndex2 == -1 || colIndex1 >= CurrentColumnCount || colIndex2 >= CurrentColumnCount) 
        {
            Console.WriteLine("Illegal position assignment! Column number is not present."); 
            return;
        }
        for (int i = 0; i < CurrentRowCount; i++) 
        {
            CellContent[i, colIndex2] = CellContent[i, colIndex1]; 
            CellDataTypes[i, colIndex2] = CellDataTypes[i, colIndex1];
        }
        Console.WriteLine("Operation is done!");
    }

    static void CutColumn(string colNo1, string colNo2)
    {
        CopyColumn(colNo1, colNo2);
        int colIndex1 = GetColIndex(colNo1);
        if (colIndex1 == -1)
            return;
        for (int i = 0; i < CurrentRowCount; i++)
        {
            CellContent[i, colIndex1] = "";
            CellDataTypes[i, colIndex1] = assignNull;
        }
    }

    static void CopyRow(int rowNo1, int rowNo2)
    {
        int rowIndex1 = rowNo1 - 1; int rowIndex2 = rowNo2 - 1;
        if (rowIndex1 < 0 || rowIndex2 < 0 || rowIndex1 >= CurrentRowCount || rowIndex2 >= CurrentRowCount)
        { 
            Console.WriteLine("Illegal position assignment! Row number is not present.");
            return;
        }
        for (int j = 0; j < CurrentColumnCount; j++)
        { 
            CellContent[rowIndex2, j] = CellContent[rowIndex1, j];
            CellDataTypes[rowIndex2, j] = CellDataTypes[rowIndex1, j];
        }
        Console.WriteLine("Operation is done!");
    }

    static void CutRow(int rowNo1, int rowNo2)
    {
        CopyRow(rowNo1, rowNo2);
        int rowIndex1 = rowNo1 - 1;
        if (rowIndex1 < 0)
            return;
        for (int j = 0; j < CurrentColumnCount; j++) 
        { 
            CellContent[rowIndex1, j] = ""; CellDataTypes[rowIndex1, j] = assignNull;
        }
    }

    static void Multiplication(string cellPos1, string cellPos2, string outputCell)
    {
        int[] index1 = ConvertCellPosToIndices(cellPos1);
        int[] index2 = ConvertCellPosToIndices(cellPos2);
        int[] output = ConvertCellPosToIndices(outputCell);

        if (!checkCellValidity(index1, true) || !checkCellValidity(index2, true) || !checkCellValidity(output, false))
            return;

        int type1 = CellDataTypes[index1[0], index1[1]];
        int type2 = CellDataTypes[index2[0], index2[1]];
        string result = null;
        int resultType = assignNull;

        // manuel integer parser
        long ManualParse(string txt)
        {
            long number = 0;
            int sign = 1;
            int start = 0;

            if (txt[0] == '-')
            {
                sign = -1;
                start = 1;
            }

            for (int i = start; i < txt.Length; i++)
                number = number * 10 + (txt[i] - '0');

            return number * sign;
        }

        if (type1 == assignInt && type2 == assignInt)
        {
            long val1 = ManualParse(CellContent[index1[0], index1[1]]);
            long val2 = ManualParse(CellContent[index2[0], index2[1]]);
            result = (val1 * val2).ToString();
            resultType = assignInt;
        }
        else if ((type1 == assignStr && type2 == assignInt) || (type1 == assignInt && type2 == assignStr))
        {
            string str = (type1 == assignStr) ? CellContent[index1[0], index1[1]] : CellContent[index2[0], index2[1]];
            string intStr = (type1 == assignInt) ? CellContent[index1[0], index1[1]] : CellContent[index2[0], index2[1]];

            long k = ManualParse(intStr);

            StringBuilder sb = new StringBuilder();
            resultType = assignStr;

            if (k >= 0)
            {
                for (int i = 0; i < k; i++) sb.Append(str);
            }
            else
            {
                string reversedStr = new string(str.Reverse().ToArray());
                for (int i = 0; i < Math.Abs(k); i++) sb.Append(reversedStr);
            }

            result = sb.ToString();
        }
        else
        {
            Console.WriteLine("Illegal operation! String – String operation is not allowed!");
            return;
        }

        CellContent[output[0], output[1]] = result;
        CellDataTypes[output[0], output[1]] = resultType;
        Console.WriteLine("Operation is done!");
    }

    static void Addition(string cellPos1, string cellPos2, string cellPos3, string outputCell)
    {
        string[] posArray = { cellPos1, cellPos2, cellPos3 };
        bool isConcatenation = false;
        long sum = 0;

        int[] output = ConvertCellPosToIndices(outputCell);
        if (!checkCellValidity(output, false)) 
            return;

        for (int i = 0; i < 3; i++)
        {
            int[] idx = ConvertCellPosToIndices(posArray[i]);
            if (!checkCellValidity(idx, true))
                return;

            int type = CellDataTypes[idx[0], idx[1]];
            string content = CellContent[idx[0], idx[1]];

            if (type == assignStr)
            {
                isConcatenation = true;
            }
            else
            {
                // manual integer parsing
                long number = 0;
                int sign = 1;
                int start = 0;

                if (content[0] == '-')
                {
                    sign = -1;
                    start = 1;
                }

                for (int c = start; c < content.Length; c++)
                {
                    number = number * 10 + (content[c] - '0');
                }

                sum += number * sign;
            }
        }

        if (isConcatenation)
        {
            Console.WriteLine("Concatenation operation will be applied!");
            Console.Write("Please select letter case: ");
            string letterCase = Console.ReadLine().Trim().ToLower();

            if (letterCase != "low" && letterCase != "up")
            {
                Console.WriteLine("Error: Letter case must be 'low' or 'up'.");
                return;
            }

            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < 3; i++)
            {
                int[] idx = ConvertCellPosToIndices(posArray[i]);
                sb.Append(CellContent[idx[0], idx[1]]);
            }

            string result = sb.ToString();
            result = (letterCase == "up") ? result.ToUpper() : result.ToLower();

            CellContent[output[0], output[1]] = result;
            CellDataTypes[output[0], output[1]] = assignStr;

            Console.WriteLine("Operation is done!");
            return;
        }

        // addition result
        CellContent[output[0], output[1]] = sum.ToString();
        CellDataTypes[output[0], output[1]] = assignInt;

        Console.WriteLine("Operation is done!");
    }


    static void Division(string cellPos1, string cellPos2, string outputCell)
    {
        int[] index1 = ConvertCellPosToIndices(cellPos1);
        int[] index2 = ConvertCellPosToIndices(cellPos2);
        int[] output = ConvertCellPosToIndices(outputCell);

        if (!checkCellValidity(index1, true) || !checkCellValidity(index2, true) || !checkCellValidity(output, false))
            return;

        int type1 = CellDataTypes[index1[0], index1[1]];
        int type2 = CellDataTypes[index2[0], index2[1]];

        string result = null;
        int resultType = assignNull;

        // MANUAL INTEGER PARSER
        long ManualParse(string txt)
        {
            long number = 0;
            int sign = 1;
            int start = 0;

            if (txt[0] == '-')
            {
                sign = -1;
                start = 1;
            }

            for (int i = start; i < txt.Length; i++)
                number = number * 10 + (txt[i] - '0');

            return number * sign;
        }

        if (type1 == assignInt && type2 == assignInt)
        {
            long val1 = ManualParse(CellContent[index1[0], index1[1]]);
            long val2 = ManualParse(CellContent[index2[0], index2[1]]);

            if (val2 == 0)
            {
                Console.WriteLine("Illegal operation! Division by zero.");
                return;
            }

            result = (val1 / val2).ToString();
            resultType = assignInt;
        }
        else if ((type1 == assignStr && type2 == assignInt) || (type1 == assignInt && type2 == assignStr))
        {
            string str = (type1 == assignStr) ? CellContent[index1[0], index1[1]] : CellContent[index2[0], index2[1]];
            string intStr = (type1 == assignInt) ? CellContent[index1[0], index1[1]] : CellContent[index2[0], index2[1]];

            long divisor = ManualParse(intStr);

            if (divisor == 0)
            {
                Console.WriteLine("Illegal operation! Division by zero.");
                return;
            }

            int strLength = str.Length;
            long k = (long)Math.Floor((double)strLength / Math.Abs(divisor));

            if (k <= 0)
            {
                Console.WriteLine("Illegal operation! Resulting piece length is zero or negative.");
                return;
            }

            resultType = assignStr;

            if (divisor > 0)
            {
                result = str.Substring(0, (int)k);
            }
            else
            {
                int startIndex = strLength - (int)k;
                string lastPart = str.Substring(startIndex, (int)k);
                result = new string(lastPart.Reverse().ToArray());
            }
        }
        else
        {
            Console.WriteLine("Illegal operation! String – String operation is not allowed!");
            return;
        }

        CellContent[output[0], output[1]] = result;
        CellDataTypes[output[0], output[1]] = resultType;
        Console.WriteLine("Operation is done!");
    }

    static void Subtraction(string cellPos1, string cellPos2, string outputCell)
    {
        int[] index1 = ConvertCellPosToIndices(cellPos1);
        int[] index2 = ConvertCellPosToIndices(cellPos2);
        int[] output = ConvertCellPosToIndices(outputCell);

        if (!checkCellValidity(index1, true) || !checkCellValidity(index2, true) || !checkCellValidity(output, false))
            return;

        int type1 = CellDataTypes[index1[0], index1[1]];
        int type2 = CellDataTypes[index2[0], index2[1]];
        string result = null;
        int resultType = assignNull;

        // manuel integer parser
        long ManualParse(string txt)
        {
            long number = 0;
            int sign = 1;
            int start = 0;

            if (txt[0] == '-')
            {
                sign = -1;
                start = 1;
            }

            for (int i = start; i < txt.Length; i++)
                number = number * 10 + (txt[i] - '0');

            return number * sign;
        }

        if (type1 == assignInt && type2 == assignInt)
        {
            long val1 = ManualParse(CellContent[index1[0], index1[1]]);
            long val2 = ManualParse(CellContent[index2[0], index2[1]]);
            result = (val1 - val2).ToString();
            resultType = assignInt;
        }
        else if ((type1 == assignStr && type2 == assignInt) || (type1 == assignInt && type2 == assignStr))
        {
            string str = (type1 == assignStr) ? CellContent[index1[0], index1[1]] : CellContent[index2[0], index2[1]];
            string intStr = (type1 == assignInt) ? CellContent[index1[0], index1[1]] : CellContent[index2[0], index2[1]];

            long asciiVal = ManualParse(intStr);

            if (asciiVal < 33 || asciiVal > 126)
            {
                Console.WriteLine("Illegal operation! The integer parameter should be in [33, 126]");
                return;
            }

            char charToRemove = (char)asciiVal;
            result = str.Replace(charToRemove.ToString(), "");
            resultType = assignStr;
        }
        else if (type1 == assignStr && type2 == assignStr)
        {
            string str1 = CellContent[index1[0], index1[1]];
            string str2 = CellContent[index2[0], index2[1]];

            string longer = (str1.Length >= str2.Length) ? str1 : str2;
            string shorter = (str1.Length < str2.Length) ? str1 : str2;

            result = longer.Replace(shorter, "");
            resultType = assignStr;
        }

        if (result != null)
        {
            CellContent[output[0], output[1]] = result;
            CellDataTypes[output[0], output[1]] = resultType;
            Console.WriteLine("Operation is done!");
        }
    }


    static void Encryption(string cellPos1, string cellPos2, string outputCell)
    {
        int[] index1 = ConvertCellPosToIndices(cellPos1);
        int[] index2 = ConvertCellPosToIndices(cellPos2);
        int[] output = ConvertCellPosToIndices(outputCell);

        if (!checkCellValidity(index1, true) || !checkCellValidity(index2, true) || !checkCellValidity(output, false)) return;

        int type1 = CellDataTypes[index1[0], index1[1]];
        int type2 = CellDataTypes[index2[0], index2[1]];

        if (type1 == type2)
        {
            Console.WriteLine("Illegal operation! Same-type (#) operation is not allowed!");
            return;
        }

        string str;
        string intStr;

        if (type1 == assignStr)
        {
            str = CellContent[index1[0], index1[1]];
            intStr = CellContent[index2[0], index2[1]];
        }
        else
        {
            str = CellContent[index2[0], index2[1]];
            intStr = CellContent[index1[0], index1[1]];
        }

        // MANUEL INTEGERPARSE
        long shift = 0;
        int sign = 1;
        int start = 0;

        if (intStr[0] == '-')
        {
            sign = -1;
            start = 1;
        }

        for (int i = start; i < intStr.Length; i++)
        {
            char c = intStr[i];
            if (c < '0' || c > '9')
            {
                Console.WriteLine("Illegal operation! Invalid integer for shift value.");
                return;
            }
            shift = shift * 10 + (c - '0');
        }

        shift *= sign;

        // ÖDEV GEREĞİ ARALIK KONTROLÜ
        if (shift < -20 || shift > 30)
        {
            Console.WriteLine("Illegal operation! The integer parameter should be in [-20, 30]");
            return;
        }

        // ŞİFRELEME (ASCII KAYDIRMA)
        StringBuilder sb = new StringBuilder();

        for (int i = 0; i < str.Length; i++)
        {
            char newChar = (char)(str[i] + shift);
            sb.Append(newChar);
        }

        string encrypted = sb.ToString();

        //SONUÇ
        CellContent[output[0], output[1]] = encrypted;
        CellDataTypes[output[0], output[1]] = assignStr;

        Console.WriteLine("Operation is done!");
        Console.WriteLine("Encrypted value: " + encrypted);
    }


    static void Main(string[] args)
    {
        initializeExcel();

        while (true)
        {
            dinamicUI();
            Console.WriteLine("COMMANDS:                               ");
            Console.ForegroundColor = ConsoleColor.DarkGray;
            Console.WriteLine(string.Join(" | ", AvailableCommands));
            Console.ForegroundColor= ConsoleColor.White;
            Console.WriteLine("RECORDS:                                ");

            for (int i = 0; i < historyCount; i++)
            {
                Console.WriteLine(CommandHistory[i]);
            }
            Console.WriteLine();

            Console.Write(">> Enter Command: ");
            string inputLine = Console.ReadLine().Trim();

            if (inputLine.ToLower() == "exit")
            {
                SaveExcelToFile();
                break;
            }

            if (string.IsNullOrEmpty(inputLine))
                continue;

            string message = "";
            string commandName;
            string[] parameters;

            int parenthesisIndex = inputLine.IndexOf('(');

            if (parenthesisIndex != -1)
            {
                commandName = inputLine.Substring(0, parenthesisIndex).Trim();
                string parameterString = inputLine.Substring(parenthesisIndex + 1).TrimEnd(')').Trim();
                parameters = parameterString.Split(',').Select(p => p.Trim()).ToArray();
            }
            else
            {
                commandName = inputLine;
                parameters = new string[0];
            }

            bool operationSuccess = false;

            switch (commandName)
            {
                case "AssignValue":
                    if (parameters.Length == 3)
                    {
                        assignValue(parameters[0], parameters[1], parameters[2]);
                        operationSuccess = true;
                    }
                    else 
                        message = "Error: AssignValue requires 3 parameters (cell, type, value).";
                    break;
                case "ClearCell":
                    if (parameters.Length == 1)
                    {
                        ClearCell(parameters[0]); operationSuccess = true;
                    }
                    else
                        message = "Error: ClearCell requires 1 parameter (cell).";
                    break;
                case "ClearAll":
                    if (parameters.Length == 0)
                    {
                        ClearAll(); operationSuccess = true;
                    }
                    else
                        message = "Error: ClearAll takes no parameters.";
                    break;
                case "AddRow":
                    if (parameters.Length == 2 && IsStringAnInteger(parameters[0])) 
                    {
                        AddRow((int)manualParse(parameters[0]), parameters[1]); operationSuccess = true;
                    } 
                    else 
                        message = "Error: AddRow requires 2 parameters (rowNo, direction).";
                    break;
                case "AddColumn":
                    if (parameters.Length == 2)
                    { 
                        AddColumn(parameters[0], parameters[1]); 
                        operationSuccess = true; 
                    }
                    else 
                        message = "Error: AddColumn requires 2 parameters (colNo, direction).";
                    break;
                case "Copy":
                    if (parameters.Length == 2) 
                    {
                        Copy(parameters[0], parameters[1]);
                        operationSuccess = true; 
                    }
                    else
                        message = "Error: Copy requires 2 parameters (sourceCell, targetCell).";
                    break;
                case "X":
                    if (parameters.Length == 2) 
                    { 
                        Cut(parameters[0], parameters[1]); operationSuccess = true; 
                    }
                    else
                        message = "Error: X (Cut) requires 2 parameters (sourceCell, targetCell).";
                    break;
                case "CopyColumn":
                    if (parameters.Length == 2) 
                    { CopyColumn(parameters[0], parameters[1]); 
                        operationSuccess = true;
                    }
                    else 
                        message = "Error: CopyColumn requires 2 parameters (sourceCol, targetCol).";
                    break;
                case "XColumn":
                    if (parameters.Length == 2)
                    {
                        CutColumn(parameters[0], parameters[1]); operationSuccess = true; 
                    }
                    else 
                        message = "Error: XColumn requires 2 parameters (sourceCol, targetCol).";
                    break;
                case "CopyRow":
                    if (parameters.Length == 2 && IsStringAnInteger(parameters[0]) && IsStringAnInteger(parameters[1]))
                    {
                        CopyRow((int)manualParse(parameters[0]), (int)manualParse(parameters[1])); operationSuccess = true; 
                    } 
                    else
                        message = "Error: CopyRow requires 2 parameters (sourceRow, targetRow).";
                    break;
                case "XRow":
                    if (parameters.Length == 2 && IsStringAnInteger(parameters[0]) && IsStringAnInteger(parameters[1]))
                    {
                        CutRow((int)manualParse(parameters[0]), (int)manualParse(parameters[1])); operationSuccess = true; 
                    } 
                    else 
                        message = "Error: XRow requires 2 parameters (sourceRow, targetRow).";
                    break;

                case "*":
                    if (parameters.Length == 3)
                    {
                        Multiplication(parameters[0], parameters[1], parameters[2]); operationSuccess = true;
                    }
                    else
                        message = "Error: * requires 3 parameters (cell1, cell2, outputCell).";
                    break;
                case "+":
                    if (parameters.Length == 4) 
                    {
                        Addition(parameters[0], parameters[1], parameters[2], parameters[3]); operationSuccess = true;
                    }
                    else if (parameters.Length == 3)
                    {
                        Addition(parameters[0], parameters[1], parameters[2], parameters[2]); operationSuccess = true; 
                    }
                    else 
                        message = "Error: + requires 3 or 4 parameters (cell1, cell2, cell3, [case/outputCell]).";
                    break;
                case "/":
                    if (parameters.Length == 3)
                    {
                        Division(parameters[0], parameters[1], parameters[2]); operationSuccess = true;
                    }
                    else
                        message = "Error: / requires 3 parameters (cell1, cell2, outputCell).";
                    break;
                case "-":
                    if (parameters.Length == 3)
                    {
                        Subtraction(parameters[0], parameters[1], parameters[2]); operationSuccess = true;
                    }
                    else message = "Error: - requires 3 parameters (cell1, cell2, outputCell).";
                    break;
                case "#":
                    if (parameters.Length == 3) 
                    {
                        Encryption(parameters[0], parameters[1], parameters[2]); operationSuccess = true; 
                    }
                    else
                        message = "Error: # requires 3 parameters (cell1, cell2, outputCell).";
                    break;

                default:
                    if (parameters.Length == 0 && ConvertCellPosToIndices(commandName) != null)
                    {
                        int[] indices = ConvertCellPosToIndices(commandName);
                        message = $"Cell content of {commandName}: {CellContent[indices[0], indices[1]]}";
                    }
                    else
                    {
                        message = $"Unknown command: {commandName}.";
                    }
                    break;
            }

            string notification = operationSuccess ? " (Operation Done!)" : " (Error/Query)";
            if (message.Contains("Illegal operation!") || message.Contains("Out of bounds") || message.Contains("Error:"))
                notification = " (Error!)";

            for (int i = historyCount; i >= 1; i--)
            {
                CommandHistory[i] = CommandHistory[i - 1];
            }
            CommandHistory[0] = $"-> {inputLine}{notification}";
            if (historyCount < MAX_HISTORY - 1)
                historyCount++;
            Console.WriteLine("Press any key to continue...");
            Console.ReadKey(true);
        }
    }
}