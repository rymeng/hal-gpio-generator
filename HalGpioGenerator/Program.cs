using OfficeOpenXml;
using System.Text;
using System.Text.RegularExpressions;

class HalGpioGenerator
{
    static void Main()
    {
        try
        {
            // Set EPPlus license context
            ExcelPackage.License.SetNonCommercialPersonal("rymeng");

            Console.WriteLine("Generation BEGIN...");

            string pinMuxFilePath = Path.Combine("./excel", "PinMux.xlsx");
            if (!File.Exists(pinMuxFilePath))
            {
                Console.WriteLine("Error:\t." +
                    ".\\excel\\PinMux.xlsx not found.");
            }
            else
            {
                using var pinMuxFilePackage = new ExcelPackage(
                    new FileInfo(pinMuxFilePath));
                var pinMuxWorksheet = pinMuxFilePackage.Workbook.Worksheets[0];

                // Ensure hal directories exist
                if (!Directory.Exists("hal"))
                {
                    Directory.CreateDirectory("hal");
                    Console.WriteLine("Info:\t" +
                        ".\\hal folder created.");
                }

                // Generate gpio.h
                var gpioHeaderFilePath = Path.Combine("./hal", "gpio.h");
                using var gpioHeaderWriter = new StreamWriter(
                    gpioHeaderFilePath,
                    false,
                    Encoding.UTF8);
                gpioHeaderWriter.NewLine = "\n";

                // Write header comments
                gpioHeaderWriter.WriteLine("/**");
                gpioHeaderWriter.WriteLine("  * @file       gpio.h");
                gpioHeaderWriter.WriteLine("  * @author     Rainer Meng");
                gpioHeaderWriter.WriteLine("  * @version    v1.0.0");
                gpioHeaderWriter.WriteLine("  * @date       2026/04/22");
                gpioHeaderWriter.WriteLine("  * @brief      " +
                    "P55 GPIO HAL library for system validation team.");
                gpioHeaderWriter.WriteLine("  */");
                gpioHeaderWriter.WriteLine("");

                // Write header guards
                gpioHeaderWriter.WriteLine("#ifndef GPIO_H");
                gpioHeaderWriter.WriteLine("#define GPIO_H");
                gpioHeaderWriter.WriteLine("");
                gpioHeaderWriter.WriteLine("#ifdef __cplusplus");
                gpioHeaderWriter.WriteLine("extern \"C\" {");
                gpioHeaderWriter.WriteLine("#endif /* __cplusplus */");
                gpioHeaderWriter.WriteLine("");

                for (int row = 2;
                    row <= pinMuxWorksheet.Dimension.End.Row;
                    row++)
                {
                    // Get GPIO name from the first column
                    string gpioName =
                        pinMuxWorksheet.Cells[row, 1].Text.Trim();
                    if (string.IsNullOrEmpty(gpioName))
                    {
                        continue;
                    }
                    if (gpioName.Length == 3)
                    {
                        gpioName = gpioName.Insert(2, "0");
                    }

                    // Get port name and pin number
                    string gpioPortName = gpioName.Substring(1, 1);
                    string gpioPinNumber = gpioName.Substring(2, 2);
                    if (gpioPinNumber.StartsWith('0'))
                    {
                        gpioPinNumber = gpioPinNumber.Substring(1, 1);
                    }

                    gpioHeaderWriter.WriteLine("#define " +
                        $"{gpioName}_GETVALUE()    " +
                        $"(GPIO{gpioPortName}->" +
                        $"DR.bit.PIN{gpioPinNumber})");

                    gpioHeaderWriter.WriteLine("#define " +
                        $"{gpioName}_DIGITAL_ENABLE()    " +
                        $"(GPIO{gpioPortName}->" +
                        $"AMODER.bit.PIN{gpioPinNumber} = 0x0UL)");
                    gpioHeaderWriter.WriteLine("#define " +
                        $"{gpioName}_ANALOG_ENABLE()    " +
                        $"(GPIO{gpioPortName}->" +
                        $"AMODER.bit.PIN{gpioPinNumber} = 0x1UL)");

                    gpioHeaderWriter.WriteLine("#define " +
                        $"{gpioName}_DIR_INPUT()    " +
                        $"(GPIO{gpioPortName}->" +
                        $"DDR.bit.PIN{gpioPinNumber} = 0x0UL)");
                    gpioHeaderWriter.WriteLine("#define " +
                        $"{gpioName}_DIR_OUTPUT()    " +
                        $"(GPIO{gpioPortName}->" +
                        $"DDR.bit.PIN{gpioPinNumber} = 0x1UL)");

                    gpioHeaderWriter.WriteLine("#define " +
                        $"{gpioName}_OD_DISABLE()    " +
                        $"(GPIO{gpioPortName}->" +
                        $"ODMODER.bit.PIN{gpioPinNumber} = 0x0UL)");
                    gpioHeaderWriter.WriteLine("#define " +
                        $"{gpioName}_OD_ENABLE()    " +
                        $"(GPIO{gpioPortName}->" +
                        $"ODMODER.bit.PIN{gpioPinNumber} = 0x1UL)");

                    gpioHeaderWriter.WriteLine("#define " +
                        $"{gpioName}_PULL_DISABLE()    " +
                        $"(GPIO{gpioPortName}->" +
                        $"PER.bit.PIN{gpioPinNumber} = 0x1UL)");
                    gpioHeaderWriter.WriteLine("#define " +
                        $"{gpioName}_PULL_UP()    " +
                        $"(GPIO{gpioPortName}->" +
                        $"PER.bit.PIN{gpioPinNumber} = 0x1UL, " +
                        $"GPIO{gpioPortName}->" +
                        $"PMODER.bit.PIN{gpioPinNumber} = 0x1UL)");
                    gpioHeaderWriter.WriteLine("#define " +
                        $"{gpioName}_PULL_DOWN()    " +
                        $"(GPIO{gpioPortName}->" +
                        $"PER.bit.PIN{gpioPinNumber} = 0x1UL, " +
                        $"GPIO{gpioPortName}->" +
                        $"PMODER.bit.PIN{gpioPinNumber} = 0x0UL)");

                    gpioHeaderWriter.WriteLine("#define " +
                        $"{gpioName}_SET()    " +
                        $"(GPIO{gpioPortName}->" +
                        $"BSR.reg = 0x1UL << {gpioPinNumber}UL)");
                    gpioHeaderWriter.WriteLine("#define " +
                        $"{gpioName}_CLR()    " +
                        $"(GPIO{gpioPortName}->" +
                        $"BRR.reg = 0x1UL << {gpioPinNumber}UL)");
                    gpioHeaderWriter.WriteLine("#define " +
                        $"{gpioName}_TOG()    " +
                        $"(GPIO{gpioPortName}->" +
                        $"TOGR.reg = 0x1UL << {gpioPinNumber}UL)");

                    int convertedGpioPinNumber = int.Parse(gpioPinNumber);

                    if ((convertedGpioPinNumber >= 0) &&
                        (convertedGpioPinNumber <= 15))
                    {
                        gpioHeaderWriter.WriteLine($"#define " +
                            $"{gpioName}_SAMPLE_SYNC()    " +
                            $"(GPIO{gpioPortName}->" +
                            $"SMPR1.bit.PIN{gpioPinNumber} = 0x0UL)");
                        gpioHeaderWriter.WriteLine($"#define " +
                            $"{gpioName}_SAMPLE_3TIMES()    " +
                            $"(GPIO{gpioPortName}->" +
                            $"SMPR1.bit.PIN{gpioPinNumber} = 0x1UL)");
                        gpioHeaderWriter.WriteLine($"#define " +
                            $"{gpioName}_SAMPLE_6TIMES()    " +
                            $"(GPIO{gpioPortName}->" +
                            $"SMPR1.bit.PIN{gpioPinNumber} = 0x2UL)");
                        gpioHeaderWriter.WriteLine($"#define " +
                            $"{gpioName}_SAMPLE_ASYNC()    " +
                            $"(GPIO{gpioPortName}->" +
                            $"SMPR1.bit.PIN{gpioPinNumber} = 0x3UL)");
                    }
                    else
                    {
                        gpioHeaderWriter.WriteLine($"#define " +
                            $"{gpioName}_SAMPLE_SYNC()    " +
                            $"(GPIO{gpioPortName}->" +
                            $"SMPR2.bit.PIN{gpioPinNumber} = 0x0UL)");
                        gpioHeaderWriter.WriteLine($"#define " +
                            $"{gpioName}_SAMPLE_3TIMES()    " +
                            $"(GPIO{gpioPortName}->" +
                            $"SMPR2.bit.PIN{gpioPinNumber} = 0x1UL)");
                        gpioHeaderWriter.WriteLine($"#define " +
                            $"{gpioName}_SAMPLE_6TIMES()    " +
                            $"(GPIO{gpioPortName}->" +
                            $"SMPR2.bit.PIN{gpioPinNumber} = 0x2UL)");
                        gpioHeaderWriter.WriteLine($"#define " +
                            $"{gpioName}_SAMPLE_ASYNC()    " +
                            $"(GPIO{gpioPortName}->" +
                            $"SMPR2.bit.PIN{gpioPinNumber} = 0x3UL)");
                    }

                    if ((convertedGpioPinNumber >= 0) &&
                        (convertedGpioPinNumber <= 15))
                    {
                        gpioHeaderWriter.WriteLine($"#define " +
                            $"AF_GPIO_{gpioName}()    " +
                            $"(GPIO{gpioPortName}->" +
                            $"MUXEGR1.bit.PIN{gpioPinNumber} = 0x0UL, " +
                            $"GPIO{gpioPortName}->" +
                            $"MUXGR1.bit.Pin{gpioPinNumber} = 0x0UL, " +
                            $"GPIO{gpioPortName}->" +
                            $"MUXR1.bit.PIN{gpioPinNumber} = 0x0UL)");
                    }
                    else
                    {
                        gpioHeaderWriter.WriteLine($"#define " +
                            $"AF_GPIO_{gpioName}()    " +
                            $"(GPIO{gpioPortName}->" +
                            $"MUXEGR2.bit.PIN{gpioPinNumber} = 0x0UL, " +
                            $"GPIO{gpioPortName}->" +
                            $"MUXGR2.bit.Pin{gpioPinNumber} = 0x0UL, " +
                            $"GPIO{gpioPortName}->" +
                            $"MUXR2.bit.PIN{gpioPinNumber} = 0x0UL)");
                    }

                    for (int col = 2; col <= 13; col++)
                    {
                        string gpioAltFunction = pinMuxWorksheet.
                            Cells[row, col].Text.Trim();
                        if (string.IsNullOrEmpty(gpioAltFunction))
                        {
                            continue;
                        }

                        // Get alternate function number
                        int gpioAltFunctionNumber = int.Parse(
                            pinMuxWorksheet.Cells[1, col].
                            Text.Trim()[3..]);

                        // Get alternate function group number and index number
                        string gpioAltFunctionGroupNumber =
                            (gpioAltFunctionNumber / 4).ToString();
                        string gpioAltFunctionIndexNumber =
                            (gpioAltFunctionNumber % 4).ToString();

                        if ((convertedGpioPinNumber >= 0) &&
                            (convertedGpioPinNumber <= 15))
                        {
                            gpioHeaderWriter.WriteLine("#define " +
                                $"AF_{gpioAltFunction}_{gpioName}()    " +
                                $"(GPIO{gpioPortName}->" +
                                $"MUXEGR1.bit.PIN{gpioPinNumber} = 0x0UL, " +
                                $"GPIO{gpioPortName}->" +
                                $"MUXGR1.bit.PIN{gpioPinNumber} = " +
                                $"0x{gpioAltFunctionGroupNumber}UL, " +
                                $"GPIO{gpioPortName}->" +
                                $"MUXR1.bit.PIN{gpioPinNumber} = " +
                                $"0x{gpioAltFunctionIndexNumber}UL)");
                        }
                        else
                        {
                            gpioHeaderWriter.WriteLine("#define " +
                                $"AF_{gpioAltFunction}_{gpioName}()    " +
                                $"(GPIO{gpioPortName}->" +
                                $"MUXEGR2.bit.PIN{gpioPinNumber} = 0x0UL, " +
                                $"GPIO{gpioPortName}->" +
                                $"MUXGR2.bit.PIN{gpioPinNumber} = " +
                                $"0x{gpioAltFunctionGroupNumber}UL, " +
                                $"GPIO{gpioPortName}->" +
                                $"MUXR2.bit.PIN{gpioPinNumber} = " +
                                $"0x{gpioAltFunctionIndexNumber}UL)");
                        }
                    }

                    for (int col = 14; col <= 16; col++)
                    {
                        string gpioAltFunction = pinMuxWorksheet.
                            Cells[row, col].Text.Trim();
                        if (string.IsNullOrEmpty(gpioAltFunction))
                        {
                            continue;
                        }

                        // Get alternate function number
                        int gpioAltFunctionNumber = int.Parse(
                            pinMuxWorksheet.Cells[1, col].
                            Text.Trim()[3..]);
                        gpioAltFunctionNumber = gpioAltFunctionNumber - 16;

                        // Get alternate function group number and index number
                        string gpioAltFunctionGroupNumber =
                            (gpioAltFunctionNumber / 4).ToString();
                        string gpioAltFunctionIndexNumber =
                            (gpioAltFunctionNumber % 4).ToString();

                        if ((convertedGpioPinNumber >= 0) &&
                            (convertedGpioPinNumber <= 15))
                        {
                            gpioHeaderWriter.WriteLine("#define " +
                                $"AF_{gpioAltFunction}_{gpioName}()    " +
                                $"(GPIO{gpioPortName}->" +
                                $"MUXEGR1.bit.PIN{gpioPinNumber} = 0x1UL, " +
                                $"GPIO{gpioPortName}->" +
                                $"MUXGR1.bit.PIN{gpioPinNumber} = " +
                                $"0x{gpioAltFunctionGroupNumber}UL, " +
                                $"GPIO{gpioPortName}->" +
                                $"MUXR1.bit.PIN{gpioPinNumber} = " +
                                $"0x{gpioAltFunctionIndexNumber}UL)");
                        }
                        else
                        {
                            gpioHeaderWriter.WriteLine("#define " +
                                $"AF_{gpioAltFunction}_{gpioName}()    " +
                                $"(GPIO{gpioPortName}->" +
                                $"MUXEGR2.bit.PIN{gpioPinNumber} = 0x1UL, " +
                                $"GPIO{gpioPortName}->" +
                                $"MUXGR2.bit.PIN{gpioPinNumber} = " +
                                $"0x{gpioAltFunctionGroupNumber}UL, " +
                                $"GPIO{gpioPortName}->" +
                                $"MUXR2.bit.PIN{gpioPinNumber} = " +
                                $"0x{gpioAltFunctionIndexNumber}UL)");
                        }
                    }
                    gpioHeaderWriter.WriteLine("");
                }

                // Write header guards
                gpioHeaderWriter.WriteLine("#ifdef __cplusplus");
                gpioHeaderWriter.WriteLine("}");
                gpioHeaderWriter.WriteLine("#endif /* __cplusplus */");
                gpioHeaderWriter.WriteLine("");
                gpioHeaderWriter.WriteLine("#endif /* GPIO_H */");

                gpioHeaderWriter.Close();
                Console.WriteLine("Info:\t." +
                    "\\hal\\gpio.h generated successfully.");

                FormatMacroLines(gpioHeaderFilePath);
                Console.WriteLine("Info:\t." +
                    "\\hal\\gpio.h formatted successfully.");

                CommentDuplicateMacroLines(gpioHeaderFilePath);
                Console.WriteLine("Info:\t." +
                    "\\hal\\gpio.h standardized successfully.");

                Console.WriteLine("Generation END.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error:\t" +
                $"{ex.Message}.");
        }
    }

    private static void FormatMacroLines(string headerFilePath)
    {
        if (!File.Exists(headerFilePath))
        {
            throw new FileNotFoundException($"Error:\t" +
                $"{headerFilePath} not found.");
        }

        string[] originalLines = File.ReadAllLines(headerFilePath);

        List<FormattableMacroLine> macroLineList = [];
        for (int i = 0; i < originalLines.Length; i++)
        {
            string line = originalLines[i];
            Regex macroLineRegex = new(@"^#define\s+(\S+)\s+(.+)$");
            Match macroLineMatch = macroLineRegex.Match(line);

            if (macroLineMatch.Success)
            {
                int macroNameStartIndex = macroLineMatch.Groups[1].Index;
                int macroNameEndIndex = macroNameStartIndex +
                    macroLineMatch.Groups[1].Length;

                int macroBodyStartIndex = macroLineMatch.Groups[2].Index;
                int macroNameBodySpacesCount =
                    macroBodyStartIndex - macroNameEndIndex;

                macroLineList.Add(
                    new FormattableMacroLine
                    {
                        LineIndex = i,
                        Line = line,
                        MacroNameEndIndex = macroNameEndIndex,
                        MacroBodyStartIndex = macroBodyStartIndex,
                        MacroNameBodySpacesCount = macroNameBodySpacesCount
                    });
            }
            else
            {
                ;
            }
        }

        if (macroLineList.Count == 0)
        {
            return;
        }
        else
        {
            int maxMacroBodyStartIndex = 0;
            foreach (var macro in macroLineList)
            {
                if (macro.MacroBodyStartIndex > maxMacroBodyStartIndex)
                {
                    maxMacroBodyStartIndex = macro.MacroBodyStartIndex;
                }
            }

            string[] processedLines = new string[originalLines.Length];
            Array.Copy(originalLines, processedLines, originalLines.Length);

            foreach (FormattableMacroLine macroLine in macroLineList)
            {
                if (macroLine.MacroBodyStartIndex < maxMacroBodyStartIndex)
                {
                    int spacesToAdd = maxMacroBodyStartIndex -
                        macroLine.MacroBodyStartIndex;
                    string processedLine =
                        macroLine.Line.Substring(0,
                            macroLine.MacroNameEndIndex) +
                        new string(' ',
                            macroLine.MacroNameBodySpacesCount +
                            spacesToAdd) +
                        macroLine.Line.Substring(
                            macroLine.MacroBodyStartIndex);
                    processedLines[macroLine.LineIndex] = processedLine;
                }
                else
                {
                    ;
                }
            }
            using var gpioHeaderWriter = new StreamWriter(
                headerFilePath,
                false,
                Encoding.UTF8);
            gpioHeaderWriter.NewLine = "\n";
            foreach (string line in processedLines)
            {
                gpioHeaderWriter.WriteLine(line);
            }
        }
    }

    private static void CommentDuplicateMacroLines(string headerFilePath)
    {
        if (!File.Exists(headerFilePath))
        {
            throw new FileNotFoundException($"Error:\t" +
                $"{headerFilePath} not found.");
        }

        string[] lines = File.ReadAllLines(headerFilePath);

        List<string> macroNameList = [];
        for (int i = 0; i < lines.Length; i++)
        {
            string line = lines[i];
            Regex macroRegex = new(@"^#define\s+(\S+)");
            Match match = macroRegex.Match(line);

            if (match.Success)
            {
                string macroName = match.Groups[1].Value;
                if (macroNameList.Contains(macroName))
                {
                    lines[i] = "// " + line;
                }
                else
                {
                    macroNameList.Add(macroName);
                }
            }
        }

        using var writer = new StreamWriter(
            headerFilePath,
            false,
            Encoding.UTF8);
        writer.NewLine = "\n";
        foreach (string line in lines)
        {
            writer.WriteLine(line);
        }
    }

    private class FormattableMacroLine
    {
        public required int LineIndex
        {
            get;
            set;
        }

        public required string Line
        {
            get;
            set;
        }

        public required int MacroNameEndIndex
        {
            get;
            set;
        }

        public required int MacroBodyStartIndex
        {
            get;
            set;
        }

        public required int MacroNameBodySpacesCount
        {
            get;
            set;
        }
    }
}
