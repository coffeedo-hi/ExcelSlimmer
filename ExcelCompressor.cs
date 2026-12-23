using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace ExcelSlimmer
{
    public class CompressionOptions
    {
        public bool CleanEmptyRowsAndCells { get; set; }
        public bool CompressImages { get; set; }
        public bool DeleteCroppedImageAreas { get; set; }
        public bool ConvertOpaquePngToJpeg { get; set; }
        public bool DeduplicateImages { get; set; }
        public int TargetPpi { get; set; }
        public int JpegQuality { get; set; }
        public int MaxImageDimension { get; set; }
        public bool RemoveCalcChain { get; set; }
        public bool RemovePrinterSettingsAndThumbnails { get; set; }
        public bool MinifyXml { get; set; }
        public string OutputDirectory { get; set; }

        public CompressionOptions()
        {
            CleanEmptyRowsAndCells = true;
            CompressImages = true;
            DeleteCroppedImageAreas = true;
            ConvertOpaquePngToJpeg = true;
            DeduplicateImages = true;
            TargetPpi = 150;
            JpegQuality = 75;
            MaxImageDimension = 1920;
            RemoveCalcChain = true;
            RemovePrinterSettingsAndThumbnails = true;
            MinifyXml = true;
            OutputDirectory = null;
        }
    }

    public class CompressionResult
    {
        public bool Success { get; set; }
        public string ErrorMessage { get; set; }
        public string InputPath { get; set; }
        public string OutputPath { get; set; }
        public long OriginalBytes { get; set; }
        public long CompressedBytes { get; set; }
        public long SavedBytes { get { return OriginalBytes - CompressedBytes; } }
        public double SavedPercent
        {
            get
            {
                if (OriginalBytes <= 0) return 0.0;
                return ((double)(OriginalBytes - CompressedBytes) / OriginalBytes) * 100.0;
            }
        }
        public TimeSpan Elapsed { get; set; }
        public int SheetsProcessed { get; set; }
        public int EmptyRowsRemoved { get; set; }
        public int EmptyCellsRemoved { get; set; }
        public int ImagesCompressed { get; set; }
        public long ImageBytesSaved { get; set; }
        public int ImagesCropped { get; set; }
        public long CroppedBytesSaved { get; set; }
        public int PngConvertedToJpeg { get; set; }
        public int DuplicateImagesRemoved { get; set; }
        public long DuplicateImageBytesSaved { get; set; }
        public int PrinterSettingsAndThumbnailsRemoved { get; set; }
        public long PrinterSettingsBytesSaved { get; set; }
        public bool CalcChainRemoved { get; set; }
        public bool HasVbaMacros { get; set; }
        public bool UsedOriginalCopyBecauseNoSmaller { get; set; }
    }

    public class ExcelCompressor
    {
        private const long MaxSingleEntryBytes = 200L * 1024 * 1024;
        private const long MaxTotalExtractedBytes = 1024L * 1024 * 1024;
        private const long MaxXmlCharacters = 100L * 1024 * 1024;
        private const int MaxImagePixelDimension = 16384;
        private const long MaxImageTotalPixels = 100000000L;

        private readonly AppLogger _logger;
        private static readonly Regex CellRefRegex = new Regex(@"^([A-Z]+)(\d+)$", RegexOptions.Compiled);

        public ExcelCompressor(AppLogger logger)
        {
            _logger = logger;
        }

        public CompressionResult Compress(string inputPath, CompressionOptions options, Action<int, string> reportProgress)
        {
            Stopwatch sw = Stopwatch.StartNew();
            CompressionResult result = new CompressionResult();
            result.InputPath = inputPath;

            if (options == null)
            {
                options = new CompressionOptions();
            }

            string tempOutputPath = null;

            try
            {
                Report(reportProgress, 0, "開始檢查來源檔案...");
                _logger.LogInfo(string.Format("===== 開始執行 Excel 壓縮減肥：{0} =====", inputPath));

                if (string.IsNullOrWhiteSpace(inputPath) || !File.Exists(inputPath))
                {
                    throw new FileNotFoundException("找不到指定的 Excel 檔案。", inputPath);
                }

                string ext = Path.GetExtension(inputPath).ToLowerInvariant();
                if (ext == ".xls")
                {
                    throw new NotSupportedException("目前不支援舊版二進位格式 (.xls)。請先在 Excel 中另存為 .xlsx 或 .xlsm 格式後再進行壓縮。");
                }
                if (ext != ".xlsx" && ext != ".xlsm")
                {
                    throw new NotSupportedException("僅支援 .xlsx 與 .xlsm 格式的 Excel 檔案（目前檔案副檔名：" + ext + "）。");
                }

                FileInfo inputInfo = new FileInfo(inputPath);
                result.OriginalBytes = inputInfo.Length;

                // Validate ZIP signature (PK\x03\x04) to detect encrypted/corrupt files early
                if (!IsZipFile(inputPath))
                {
                    throw new InvalidDataException("檔案不是有效的 OpenXML (.xlsx/.xlsm) 格式，可能已受密碼加密保護或檔案損毀。");
                }

                string outputPath = GenerateUniqueOutputPath(inputPath, options.OutputDirectory);
                result.OutputPath = outputPath;
                string outputDir = Path.GetDirectoryName(outputPath) ?? Environment.CurrentDirectory;
                tempOutputPath = Path.Combine(outputDir, ".excelslimmer_" + Guid.NewGuid().ToString("N") + ".tmp");

                _logger.LogInfo(string.Format("來源檔案大小：{0} ({1:N0} bytes)", FormatBytes(result.OriginalBytes), result.OriginalBytes));
                _logger.LogInfo(string.Format("目標輸出路徑：{0}", outputPath));

                Report(reportProgress, 5, "正在讀取 Excel 壓縮結構...");

                bool hasCalcChain = false;

                using (FileStream inputStream = new FileStream(inputPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (ZipArchive sourceArchive = new ZipArchive(inputStream, ZipArchiveMode.Read))
                {
                    result.HasVbaMacros = string.Equals(ext, ".xlsm", StringComparison.OrdinalIgnoreCase)
                        || sourceArchive.Entries.Any(e =>
                            string.Equals(NormalizeEntryName(e.FullName), "xl/vbaProject.bin", StringComparison.OrdinalIgnoreCase));

                    if (result.HasVbaMacros)
                    {
                        _logger.LogWarning("偵測到 VBA 巨集 (.xlsm / vbaProject.bin)，壓縮後將原樣保留巨集，請確認檔案來源可信。");
                    }

                    if (options.RemoveCalcChain)
                    {
                        hasCalcChain = sourceArchive.Entries.Any(e =>
                            string.Equals(NormalizeEntryName(e.FullName), "xl/calcChain.xml", StringComparison.OrdinalIgnoreCase));
                    }

                    long pass1ReadBytes = 0;

                    // Pre-analyze & optimize all images in a unified single pass (crop + Target PPI + MaxDim + opaque PNG->JPEG)
                    Dictionary<string, OptimizedMedia> optimizedMediaMap = new Dictionary<string, OptimizedMedia>(StringComparer.OrdinalIgnoreCase);
                    HashSet<string> croppedMediaPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    Dictionary<string, string> renamedMediaMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    Dictionary<string, Dictionary<string, string>> drawingRelsMap = new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);
                    HashSet<string> duplicateMediaToRemove = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                    if (options.DeleteCroppedImageAreas || options.CompressImages)
                    {
                        Report(reportProgress, 8, "正在分析與最佳化內嵌圖片...");
                        PrepareOptimizedImages(
                            sourceArchive,
                            options,
                            result,
                            optimizedMediaMap,
                            croppedMediaPaths,
                            renamedMediaMap,
                            drawingRelsMap,
                            ref pass1ReadBytes,
                            reportProgress);
                    }

                    if (options.DeduplicateImages)
                    {
                        Report(reportProgress, 46, "正在檢查重複圖片...");
                        DeduplicateMedia(
                            sourceArchive,
                            optimizedMediaMap,
                            renamedMediaMap,
                            duplicateMediaToRemove,
                            result,
                            ref pass1ReadBytes);
                    }

                    int totalEntries = sourceArchive.Entries.Count;
                    int processedEntries = 0;
                    long pass2ReadBytes = 0;

                    using (FileStream outStream = new FileStream(tempOutputPath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    using (ZipArchive destArchive = new ZipArchive(outStream, ZipArchiveMode.Create))
                    {
                        foreach (ZipArchiveEntry entry in sourceArchive.Entries)
                        {
                            processedEntries++;
                            int pct = 50 + (int)((processedEntries / (double)Math.Max(1, totalEntries)) * 43.0);
                            string normalizedName = NormalizeEntryName(entry.FullName);

                            // Skip directory entries
                            if (string.IsNullOrEmpty(entry.Name) && normalizedName.EndsWith("/"))
                            {
                                continue;
                            }

                            // 1. Remove calcChain.xml if enabled
                            if (hasCalcChain && string.Equals(normalizedName, "xl/calcChain.xml", StringComparison.OrdinalIgnoreCase))
                            {
                                result.CalcChainRemoved = true;
                                _logger.LogInfo("已移除快取檔案：xl/calcChain.xml（Excel 開啟時會自動重建）");
                                Report(reportProgress, pct, "移除運算鏈快取 (calcChain.xml)...");
                                continue;
                            }

                            // 1.5. Remove duplicate media entries if enabled
                            if (duplicateMediaToRemove.Contains(normalizedName))
                            {
                                continue;
                            }

                            // 1.6. Remove printerSettings & thumbnail if enabled
                            if (options.RemovePrinterSettingsAndThumbnails && IsPrinterSettingsOrThumbnail(normalizedName))
                            {
                                result.PrinterSettingsAndThumbnailsRemoved++;
                                result.PrinterSettingsBytesSaved += entry.Length;
                                _logger.LogInfo(string.Format("已移除附屬快取：{0} ({1})", normalizedName, FormatBytes(entry.Length)));
                                continue;
                            }

                            byte[] originalData = ReadEntryBytes(entry, ref pass2ReadBytes);
                            byte[] finalData = originalData;
                            string destEntryName = entry.FullName;

                            // 2. Update [Content_Types].xml
                            if (string.Equals(normalizedName, "[Content_Types].xml", StringComparison.OrdinalIgnoreCase))
                            {
                                finalData = UpdateContentTypes(
                                    originalData,
                                    hasCalcChain,
                                    options.RemovePrinterSettingsAndThumbnails,
                                    renamedMediaMap,
                                    duplicateMediaToRemove,
                                    options.MinifyXml);
                            }
                            // 3. Update .rels files (calcChain removal + printer/thumbnail removal + renamed/deduped media targets)
                            else if (normalizedName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
                            {
                                byte[] relsData = originalData;
                                if (hasCalcChain && string.Equals(normalizedName, "xl/_rels/workbook.xml.rels", StringComparison.OrdinalIgnoreCase))
                                {
                                    relsData = RemoveCalcChainFromWorkbookRels(relsData, options.MinifyXml);
                                }
                                if (options.RemovePrinterSettingsAndThumbnails)
                                {
                                    byte[] cleanedRels = RemovePrinterAndThumbnailFromRels(relsData, options.MinifyXml);
                                    if (cleanedRels != null)
                                    {
                                        relsData = cleanedRels;
                                    }
                                }
                                if (renamedMediaMap.Count > 0)
                                {
                                    string ownerPath = GetOwnerPathFromRelsPath(normalizedName);
                                    byte[] updatedRels = UpdateRelsTargets(relsData, ownerPath, renamedMediaMap, options.MinifyXml);
                                    if (updatedRels != null)
                                    {
                                        relsData = updatedRels;
                                    }
                                }
                                else if (options.MinifyXml)
                                {
                                    byte[] minified = TryMinifyXml(relsData);
                                    if (minified != null && minified.Length < relsData.Length)
                                    {
                                        relsData = minified;
                                    }
                                }
                                finalData = relsData;
                            }
                            // 4. Clean empty rows & cells in worksheets (and strip <pageSetup r:id> if printerSettings removed)
                            else if (IsWorksheetXml(normalizedName) && (options.CleanEmptyRowsAndCells || options.RemovePrinterSettingsAndThumbnails))
                            {
                                Report(reportProgress, pct, "正在清理工作表：" + entry.Name);
                                int rowsRemoved = 0;
                                int cellsRemoved = 0;
                                byte[] cleaned = options.CleanEmptyRowsAndCells
                                    ? CleanWorksheetXml(originalData, options.MinifyXml, options.RemovePrinterSettingsAndThumbnails, out rowsRemoved, out cellsRemoved)
                                    : StripPageSetupRelIdFromWorksheet(originalData, options.MinifyXml);

                                result.SheetsProcessed++;
                                result.EmptyRowsRemoved += rowsRemoved;
                                result.EmptyCellsRemoved += cellsRemoved;

                                if (cleaned != null && (cleaned.Length <= originalData.Length || options.RemovePrinterSettingsAndThumbnails))
                                {
                                    finalData = cleaned;
                                }

                                if (rowsRemoved > 0 || cellsRemoved > 0)
                                {
                                    _logger.LogInfo(string.Format("工作表 {0}：移除 {1:N0} 空白列、{2:N0} 空白儲存格",
                                        entry.Name, rowsRemoved, cellsRemoved));
                                }
                            }
                            // 5. Remove <a:srcRect> from drawing XML for images that were physically cropped
                            else if (croppedMediaPaths.Count > 0 && IsDrawingXml(normalizedName))
                            {
                                Dictionary<string, string> relsForDrawing;
                                if (drawingRelsMap.TryGetValue(normalizedName, out relsForDrawing))
                                {
                                    byte[] updatedDrawing = StripAppliedCropRectsFromDrawing(originalData, relsForDrawing, croppedMediaPaths, options.MinifyXml);
                                    if (updatedDrawing != null)
                                    {
                                        finalData = updatedDrawing;
                                    }
                                }
                            }
                            // 6. Write optimized image (and use renamed .jpg path if converted from opaque PNG)
                            else if (optimizedMediaMap.ContainsKey(normalizedName))
                            {
                                OptimizedMedia optMedia = optimizedMediaMap[normalizedName];
                                finalData = optMedia.Data;
                                destEntryName = optMedia.NewEntryPath;
                            }
                            // 7. Minify other XML files
                            else if (options.MinifyXml && IsXmlOrRels(normalizedName))
                            {
                                byte[] minified = TryMinifyXml(originalData);
                                if (minified != null && minified.Length < originalData.Length)
                                {
                                    finalData = minified;
                                }
                            }

                            // Write entry with optimal ZIP compression
                            ZipArchiveEntry destEntry = destArchive.CreateEntry(destEntryName, CompressionLevel.Optimal);
                            destEntry.LastWriteTime = entry.LastWriteTime;
                            using (Stream destEntryStream = destEntry.Open())
                            {
                                destEntryStream.Write(finalData, 0, finalData.Length);
                            }
                        }
                    }
                }

                Report(reportProgress, 95, "正在完成檔案寫入與驗證...");

                FileInfo tempInfo = new FileInfo(tempOutputPath);

                // Ensure we never produce a larger file than the original
                if (tempInfo.Length >= result.OriginalBytes)
                {
                    File.Delete(tempOutputPath);
                    File.Copy(inputPath, outputPath, false);
                    result.CompressedBytes = result.OriginalBytes;
                    result.UsedOriginalCopyBecauseNoSmaller = true;
                    _logger.LogWarning("此檔案已接近最佳壓縮狀態，壓縮後未更小，已保留原結構另存新檔。");
                }
                else
                {
                    File.Move(tempOutputPath, outputPath);
                    result.CompressedBytes = tempInfo.Length;
                }

                sw.Stop();
                result.Elapsed = sw.Elapsed;
                result.Success = true;

                Report(reportProgress, 100, "執行完成！");
                _logger.LogSuccess(string.Format(
                    "壓縮成功！輸出檔案：{0} | 原始大小：{1} -> 壓縮後：{2} | 減少：{3} ({4:F2}%) | 耗時：{5:F2} 秒",
                    result.OutputPath,
                    FormatBytes(result.OriginalBytes),
                    FormatBytes(result.CompressedBytes),
                    FormatBytes(result.SavedBytes),
                    result.SavedPercent,
                    result.Elapsed.TotalSeconds));
            }
            catch (Exception ex)
            {
                sw.Stop();
                result.Elapsed = sw.Elapsed;
                result.Success = false;
                result.ErrorMessage = ex.Message;

                if (!string.IsNullOrEmpty(tempOutputPath) && File.Exists(tempOutputPath))
                {
                    try { File.Delete(tempOutputPath); } catch { }
                }

                _logger.LogError(string.Format("壓縮失敗（來源：{0}）：{1}", inputPath, ex.Message), ex);
                Report(reportProgress, 0, "執行失敗：" + ex.Message);
            }

            return result;
        }

        public static string GenerateUniqueOutputPath(string inputPath, string outputDirectory)
        {
            string dir = string.IsNullOrWhiteSpace(outputDirectory)
                ? Path.GetDirectoryName(inputPath)
                : outputDirectory;

            if (string.IsNullOrEmpty(dir))
            {
                dir = Environment.CurrentDirectory;
            }
            if (!Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            string nameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
            string ext = Path.GetExtension(inputPath);

            string candidate = Path.Combine(dir, nameWithoutExt + "_compressed" + ext);
            if (!File.Exists(candidate))
            {
                return candidate;
            }

            string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
            candidate = Path.Combine(dir, string.Format("{0}_compressed_{1}{2}", nameWithoutExt, timestamp, ext));
            if (!File.Exists(candidate))
            {
                return candidate;
            }

            int counter = 1;
            while (true)
            {
                candidate = Path.Combine(dir, string.Format("{0}_compressed_{1}_{2}{3}", nameWithoutExt, timestamp, counter, ext));
                if (!File.Exists(candidate))
                {
                    return candidate;
                }
                counter++;
            }
        }

        public static string FormatBytes(long bytes)
        {
            string[] units = { "B", "KB", "MB", "GB" };
            double size = Math.Abs(bytes);
            int unitIndex = 0;
            while (size >= 1024.0 && unitIndex < units.Length - 1)
            {
                size /= 1024.0;
                unitIndex++;
            }
            string sign = bytes < 0 ? "-" : "";
            return string.Format("{0}{1:0.##} {2}", sign, size, units[unitIndex]);
        }

        private static void Report(Action<int, string> callback, int percent, string message)
        {
            if (callback != null)
            {
                callback(percent, message);
            }
        }

        private static string NormalizeEntryName(string name)
        {
            return name.Replace('\\', '/').TrimStart('/');
        }

        private static bool IsZipFile(string path)
        {
            byte[] header = new byte[4];
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                if (fs.Length < 4) return false;
                int read = fs.Read(header, 0, 4);
                if (read < 4) return false;
            }
            return header[0] == 0x50 && header[1] == 0x4B && header[2] == 0x03 && header[3] == 0x04;
        }

        private static byte[] ReadEntryBytes(ZipArchiveEntry entry, ref long totalReadBytes)
        {
            if (entry.Length > MaxSingleEntryBytes)
            {
                throw new InvalidDataException(string.Format(
                    "檔案項目「{0}」解壓縮後大小超過安全上限 ({1})，已中止處理以防止記憶體耗盡。",
                    entry.FullName, FormatBytes(MaxSingleEntryBytes)));
            }

            using (Stream s = entry.Open())
            using (MemoryStream ms = new MemoryStream())
            {
                byte[] buffer = new byte[81920];
                long entryRead = 0;
                int bytesRead;
                while ((bytesRead = s.Read(buffer, 0, buffer.Length)) > 0)
                {
                    entryRead += bytesRead;
                    totalReadBytes += bytesRead;

                    if (entryRead > MaxSingleEntryBytes)
                    {
                        throw new InvalidDataException(string.Format(
                            "檔案項目「{0}」實際解壓縮大小超過安全上限 ({1})，已中止處理（疑似異常壓縮檔）。",
                            entry.FullName, FormatBytes(MaxSingleEntryBytes)));
                    }

                    if (totalReadBytes > MaxTotalExtractedBytes)
                    {
                        throw new InvalidDataException(string.Format(
                            "Excel 內部解壓縮總量超過安全上限 ({0})，已中止處理以防止 ZIP 炸彈風險。",
                            FormatBytes(MaxTotalExtractedBytes)));
                    }

                    ms.Write(buffer, 0, bytesRead);
                }
                return ms.ToArray();
            }
        }

        private static XDocument LoadSafeXml(byte[] data, LoadOptions loadOptions)
        {
            XmlReaderSettings settings = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersFromEntities = 1024,
                MaxCharactersInDocument = MaxXmlCharacters,
                IgnoreWhitespace = false
            };

            using (MemoryStream ms = new MemoryStream(data))
            using (XmlReader reader = XmlReader.Create(ms, settings))
            {
                return XDocument.Load(reader, loadOptions);
            }
        }

        private static bool IsWorksheetXml(string normalizedName)
        {
            return normalizedName.StartsWith("xl/worksheets/sheet", StringComparison.OrdinalIgnoreCase)
                && normalizedName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsCompressibleImage(string normalizedName)
        {
            if (!normalizedName.StartsWith("xl/media/", StringComparison.OrdinalIgnoreCase))
                return false;

            string ext = Path.GetExtension(normalizedName).ToLowerInvariant();
            return ext == ".jpg" || ext == ".jpeg" || ext == ".png";
        }

        private static bool IsXmlOrRels(string normalizedName)
        {
            return normalizedName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
                || normalizedName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase);
        }

        private static byte[] RemoveCalcChainFromContentTypes(byte[] data, bool minify)
        {
            try
            {
                XDocument doc = LoadSafeXml(data, LoadOptions.PreserveWhitespace);
                XElement root = doc.Root;
                if (root != null)
                {
                    List<XElement> toRemove = root.Elements()
                        .Where(el => el.Name.LocalName == "Override"
                            && el.Attribute("PartName") != null
                            && string.Equals(el.Attribute("PartName").Value, "/xl/calcChain.xml", StringComparison.OrdinalIgnoreCase))
                        .ToList();

                    foreach (XElement el in toRemove)
                    {
                        el.Remove();
                    }
                }
                return SaveXDocument(doc, minify);
            }
            catch
            {
                return data;
            }
        }

        private static byte[] RemoveCalcChainFromWorkbookRels(byte[] data, bool minify)
        {
            try
            {
                XDocument doc = LoadSafeXml(data, LoadOptions.PreserveWhitespace);
                XElement root = doc.Root;
                if (root != null)
                {
                    List<XElement> toRemove = root.Elements()
                        .Where(el => el.Name.LocalName == "Relationship"
                            && el.Attribute("Target") != null
                            && el.Attribute("Target").Value.IndexOf("calcChain.xml", StringComparison.OrdinalIgnoreCase) >= 0)
                        .ToList();

                    foreach (XElement el in toRemove)
                    {
                        el.Remove();
                    }
                }
                return SaveXDocument(doc, minify);
            }
            catch
            {
                return data;
            }
        }

        private static byte[] TryMinifyXml(byte[] data)
        {
            try
            {
                XDocument doc = LoadSafeXml(data, LoadOptions.None);
                return SaveXDocument(doc, true);
            }
            catch
            {
                return null;
            }
        }

        private static byte[] SaveXDocument(XDocument doc, bool minify)
        {
            using (MemoryStream outMs = new MemoryStream())
            {
                if (minify)
                {
                    doc.Save(outMs, SaveOptions.DisableFormatting);
                }
                else
                {
                    doc.Save(outMs, SaveOptions.None);
                }
                return outMs.ToArray();
            }
        }

        private static bool IsPrinterSettingsOrThumbnail(string normalizedName)
        {
            return normalizedName.StartsWith("xl/printerSettings/", StringComparison.OrdinalIgnoreCase)
                || normalizedName.StartsWith("docProps/thumbnail.", StringComparison.OrdinalIgnoreCase);
        }

        private static byte[] StripPageSetupRelIdFromWorksheet(byte[] data, bool minify)
        {
            try
            {
                XDocument doc = LoadSafeXml(data, LoadOptions.None);
                XElement root = doc.Root;
                if (root == null) return null;

                bool modified = StripPageSetupRelIdElement(root);
                if (!modified && !minify) return null;
                return SaveXDocument(doc, minify);
            }
            catch
            {
                return null;
            }
        }

        private static bool StripPageSetupRelIdElement(XElement root)
        {
            bool modified = false;
            foreach (XElement ps in root.Elements().Where(el => el.Name.LocalName == "pageSetup"))
            {
                XAttribute relIdAttr = ps.Attributes().FirstOrDefault(a => a.Name.LocalName == "id");
                if (relIdAttr != null)
                {
                    relIdAttr.Remove();
                    modified = true;
                }
            }
            return modified;
        }

        private static byte[] CleanWorksheetXml(byte[] data, bool minify, bool stripPageSetupRelId, out int emptyRowsRemoved, out int emptyCellsRemoved)
        {
            emptyRowsRemoved = 0;
            emptyCellsRemoved = 0;

            try
            {
                XDocument doc = LoadSafeXml(data, LoadOptions.None);
                XElement root = doc.Root;
                if (root == null) return null;

                if (stripPageSetupRelId)
                {
                    StripPageSetupRelIdElement(root);
                }

                XNamespace ns = root.GetDefaultNamespace();
                XElement sheetData = root.Element(ns + "sheetData");
                if (sheetData == null) return SaveXDocument(doc, minify);

                    // Collect all row/column bounds used by merged cells so we never strip them
                    int maxMergedRow = 0;
                    int maxMergedCol = 0;
                    HashSet<int> mergedRows = new HashSet<int>();
                    XElement mergeCells = root.Element(ns + "mergeCells");
                    if (mergeCells != null)
                    {
                        foreach (XElement mc in mergeCells.Elements(ns + "mergeCell"))
                        {
                            XAttribute refAttr = mc.Attribute("ref");
                            if (refAttr == null) continue;
                            string[] parts = refAttr.Value.Split(':');
                            int r1, c1, r2, c2;
                            if (parts.Length == 2
                                && TryParseCellRef(parts[0], out c1, out r1)
                                && TryParseCellRef(parts[1], out c2, out r2))
                            {
                                if (r2 > maxMergedRow) maxMergedRow = r2;
                                if (c2 > maxMergedCol) maxMergedCol = c2;
                                for (int r = r1; r <= r2; r++)
                                {
                                    mergedRows.Add(r);
                                }
                            }
                        }
                    }

                    List<XElement> rows = sheetData.Elements(ns + "row").ToList();
                    int minUsedRow = int.MaxValue;
                    int maxUsedRow = 0;
                    int minUsedCol = int.MaxValue;
                    int maxUsedCol = 0;

                    // First pass: trim trailing empty cells in each row and track used rows
                    int lastNonEmptyRowIndex = -1;

                    for (int i = 0; i < rows.Count; i++)
                    {
                        XElement row = rows[i];
                        int rowNum = i + 1;
                        XAttribute rAttr = row.Attribute("r");
                        if (rAttr != null)
                        {
                            int parsedRow;
                            if (int.TryParse(rAttr.Value, out parsedRow))
                            {
                                rowNum = parsedRow;
                            }
                        }

                        bool isMergedRow = mergedRows.Contains(rowNum);
                        List<XElement> cells = row.Elements(ns + "c").ToList();

                        // Trim trailing empty cells (no value <v>, no formula <f>, no inline string <is>)
                        if (!isMergedRow)
                        {
                            for (int cIdx = cells.Count - 1; cIdx >= 0; cIdx--)
                            {
                                XElement cell = cells[cIdx];
                                if (IsCellEmpty(cell, ns))
                                {
                                    cell.Remove();
                                    cells.RemoveAt(cIdx);
                                    emptyCellsRemoved++;
                                }
                                else
                                {
                                    break;
                                }
                            }
                        }

                        bool rowHasData = isMergedRow || cells.Any(c => !IsCellEmpty(c, ns));
                        if (rowHasData)
                        {
                            lastNonEmptyRowIndex = i;
                            if (rowNum < minUsedRow) minUsedRow = rowNum;
                            if (rowNum > maxUsedRow) maxUsedRow = rowNum;

                            foreach (XElement cell in cells)
                            {
                                XAttribute cellRef = cell.Attribute("r");
                                if (cellRef != null)
                                {
                                    int cNum, rNum;
                                    if (TryParseCellRef(cellRef.Value, out cNum, out rNum))
                                    {
                                        if (cNum < minUsedCol) minUsedCol = cNum;
                                        if (cNum > maxUsedCol) maxUsedCol = cNum;
                                    }
                                }
                            }
                        }
                    }

                    // Second pass: remove trailing completely empty rows after the last data/merged row
                    for (int i = rows.Count - 1; i > lastNonEmptyRowIndex; i--)
                    {
                        XElement row = rows[i];
                        int remainingCells = row.Elements(ns + "c").Count();
                        emptyCellsRemoved += remainingCells;
                        row.Remove();
                        emptyRowsRemoved++;
                    }

                    // Update <dimension ref="..."/> if we have valid used bounds
                    if (maxMergedRow > maxUsedRow) maxUsedRow = maxMergedRow;
                    if (maxMergedCol > maxUsedCol) maxUsedCol = maxMergedCol;

                    XElement dimension = root.Element(ns + "dimension");
                    if (dimension != null && maxUsedRow > 0 && maxUsedCol > 0 && minUsedRow != int.MaxValue && minUsedCol != int.MaxValue)
                    {
                        string newRef = string.Format("{0}{1}:{2}{3}",
                            ColumnIndexToLetters(minUsedCol), minUsedRow,
                            ColumnIndexToLetters(maxUsedCol), maxUsedRow);
                        dimension.SetAttributeValue("ref", newRef);
                    }

                    return SaveXDocument(doc, minify);
            }
            catch
            {
                return null;
            }
        }

        private static bool IsCellEmpty(XElement cell, XNamespace ns)
        {
            return cell.Element(ns + "v") == null
                && cell.Element(ns + "f") == null
                && cell.Element(ns + "is") == null;
        }

        private static bool TryParseCellRef(string cellRef, out int colIndex, out int rowIndex)
        {
            colIndex = 0;
            rowIndex = 0;
            if (string.IsNullOrEmpty(cellRef)) return false;

            Match m = CellRefRegex.Match(cellRef.Trim().ToUpperInvariant());
            if (!m.Success) return false;

            string letters = m.Groups[1].Value;
            int col = 0;
            for (int i = 0; i < letters.Length; i++)
            {
                col = col * 26 + (letters[i] - 'A' + 1);
            }

            int row;
            if (!int.TryParse(m.Groups[2].Value, out row)) return false;

            colIndex = col;
            rowIndex = row;
            return true;
        }

        private static string ColumnIndexToLetters(int colIndex)
        {
            StringBuilder sb = new StringBuilder();
            int n = colIndex;
            while (n > 0)
            {
                int rem = (n - 1) % 26;
                sb.Insert(0, (char)('A' + rem));
                n = (n - 1) / 26;
            }
            return sb.ToString();
        }

        private struct CropRect : IEquatable<CropRect>
        {
            public int L;
            public int T;
            public int R;
            public int B;

            public bool HasPositiveCrop
            {
                get
                {
                    return L >= 0 && T >= 0 && R >= 0 && B >= 0
                        && (L > 0 || T > 0 || R > 0 || B > 0)
                        && (L + R < 100000) && (T + B < 100000);
                }
            }

            public bool Equals(CropRect other)
            {
                return L == other.L && T == other.T && R == other.R && B == other.B;
            }
        }

        private static bool IsDrawingXml(string normalizedName)
        {
            return normalizedName.StartsWith("xl/drawings/", StringComparison.OrdinalIgnoreCase)
                && normalizedName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
                && normalizedName.IndexOf("/_rels/", StringComparison.OrdinalIgnoreCase) < 0;
        }

        private static bool IsCroppableImageFormat(string normalizedName)
        {
            if (!normalizedName.StartsWith("xl/media/", StringComparison.OrdinalIgnoreCase))
                return false;

            string ext = Path.GetExtension(normalizedName).ToLowerInvariant();
            return ext == ".jpg" || ext == ".jpeg" || ext == ".png" || ext == ".bmp" || ext == ".gif";
        }

        private static string ResolveRelativeZipPath(string basePartPath, string target)
        {
            if (string.IsNullOrEmpty(target)) return string.Empty;
            string cleaned = target.Replace('\\', '/');
            if (cleaned.StartsWith("/"))
            {
                return cleaned.TrimStart('/');
            }

            string baseDir = "";
            int lastSlash = basePartPath.LastIndexOf('/');
            if (lastSlash >= 0)
            {
                baseDir = basePartPath.Substring(0, lastSlash);
            }

            List<string> segments = new List<string>();
            if (!string.IsNullOrEmpty(baseDir))
            {
                foreach (string s in baseDir.Split('/'))
                {
                    if (!string.IsNullOrEmpty(s)) segments.Add(s);
                }
            }

            foreach (string s in cleaned.Split('/'))
            {
                if (s == "." || string.IsNullOrEmpty(s)) continue;
                if (s == "..")
                {
                    if (segments.Count > 0) segments.RemoveAt(segments.Count - 1);
                }
                else
                {
                    segments.Add(s);
                }
            }

            return string.Join("/", segments.ToArray());
        }

        private class OptimizedMedia
        {
            public string NewEntryPath;
            public byte[] Data;
        }

        private void PrepareOptimizedImages(
            ZipArchive sourceArchive,
            CompressionOptions options,
            CompressionResult result,
            Dictionary<string, OptimizedMedia> optimizedMediaMap,
            HashSet<string> croppedMediaPaths,
            Dictionary<string, string> renamedMediaMap,
            Dictionary<string, Dictionary<string, string>> drawingRelsMap,
            ref long totalReadBytes,
            Action<int, string> reportProgress)
        {
            try
            {
                Dictionary<string, ZipArchiveEntry> entryLookup = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
                HashSet<string> existingPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (ZipArchiveEntry e in sourceArchive.Entries)
                {
                    string norm = NormalizeEntryName(e.FullName);
                    existingPaths.Add(norm);
                    if (!entryLookup.ContainsKey(norm))
                    {
                        entryLookup[norm] = e;
                    }
                }

                // Track any media referenced outside xl/drawings/_rels/ so we never crop or PPI-shrink shared non-drawing media
                HashSet<string> externallyReferencedMedia = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (KeyValuePair<string, ZipArchiveEntry> kv in entryLookup)
                {
                    string norm = kv.Key;
                    if (!norm.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
                    if (norm.StartsWith("xl/drawings/_rels/", StringComparison.OrdinalIgnoreCase)) continue;

                    string ownerPath = GetOwnerPathFromRelsPath(norm);
                    Dictionary<string, string> rels = ParseRelsEntry(kv.Value, ownerPath, ref totalReadBytes);
                    foreach (string target in rels.Values)
                    {
                        if (target.StartsWith("xl/media/", StringComparison.OrdinalIgnoreCase))
                        {
                            externallyReferencedMedia.Add(target);
                        }
                    }
                }

                // Collect crop rects & displayed sizes (in EMUs) per media path across all drawings
                Dictionary<string, List<CropRect>> mediaCrops = new Dictionary<string, List<CropRect>>(StringComparer.OrdinalIgnoreCase);
                Dictionary<string, long> maxDisplayWidthEmu = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
                Dictionary<string, long> maxDisplayHeightEmu = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);

                foreach (KeyValuePair<string, ZipArchiveEntry> kv in entryLookup)
                {
                    string drawingPath = kv.Key;
                    if (!IsDrawingXml(drawingPath)) continue;

                    string drawingDir = drawingPath.Substring(0, drawingPath.LastIndexOf('/'));
                    string drawingFileName = Path.GetFileName(drawingPath);
                    string relsPath = drawingDir + "/_rels/" + drawingFileName + ".rels";

                    ZipArchiveEntry relsEntry;
                    if (!entryLookup.TryGetValue(relsPath, out relsEntry)) continue;

                    Dictionary<string, string> rels = ParseRelsEntry(relsEntry, drawingPath, ref totalReadBytes);
                    drawingRelsMap[drawingPath] = rels;

                    byte[] drawingBytes = ReadEntryBytes(kv.Value, ref totalReadBytes);
                    XDocument doc = LoadSafeXml(drawingBytes, LoadOptions.None);
                    if (doc.Root == null) continue;

                    foreach (XElement pic in doc.Descendants().Where(el => el.Name.LocalName == "pic"))
                        {
                            XElement blipFill = pic.Elements().FirstOrDefault(el => el.Name.LocalName == "blipFill");
                            if (blipFill == null) continue;

                            XElement blip = blipFill.Elements().FirstOrDefault(el => el.Name.LocalName == "blip");
                            if (blip == null) continue;

                            XAttribute embedAttr = blip.Attributes().FirstOrDefault(a => a.Name.LocalName == "embed");
                            if (embedAttr == null) continue;

                            string mediaPath;
                            if (!rels.TryGetValue(embedAttr.Value, out mediaPath)) continue;
                            if (!mediaPath.StartsWith("xl/media/", StringComparison.OrdinalIgnoreCase)) continue;

                            CropRect rect = new CropRect();
                            XElement srcRect = blipFill.Elements().FirstOrDefault(el => el.Name.LocalName == "srcRect");
                            if (srcRect != null)
                            {
                                rect.L = ParseIntAttr(srcRect, "l");
                                rect.T = ParseIntAttr(srcRect, "t");
                                rect.R = ParseIntAttr(srcRect, "r");
                                rect.B = ParseIntAttr(srcRect, "b");
                            }

                            List<CropRect> list;
                            if (!mediaCrops.TryGetValue(mediaPath, out list))
                            {
                                list = new List<CropRect>();
                                mediaCrops[mediaPath] = list;
                            }
                            list.Add(rect);

                            // Read displayed physical size <spPr><xfrm><ext cx="..." cy="..."/></xfrm></spPr>
                            XElement spPr = pic.Elements().FirstOrDefault(el => el.Name.LocalName == "spPr");
                            if (spPr != null)
                            {
                                XElement xfrm = spPr.Elements().FirstOrDefault(el => el.Name.LocalName == "xfrm");
                                if (xfrm != null)
                                {
                                    XElement ext = xfrm.Elements().FirstOrDefault(el => el.Name.LocalName == "ext");
                                    if (ext != null)
                                    {
                                        long cx = ParseLongAttr(ext, "cx");
                                        long cy = ParseLongAttr(ext, "cy");
                                        if (cx > 0 && cy > 0)
                                        {
                                            long curW;
                                            if (!maxDisplayWidthEmu.TryGetValue(mediaPath, out curW) || cx > curW)
                                            {
                                                maxDisplayWidthEmu[mediaPath] = cx;
                                            }
                                            long curH;
                                            if (!maxDisplayHeightEmu.TryGetValue(mediaPath, out curH) || cy > curH)
                                            {
                                                maxDisplayHeightEmu[mediaPath] = cy;
                                            }
                                        }
                                    }
                                }
                            }
                        }
                }

                // Collect all media entries to process
                List<KeyValuePair<string, ZipArchiveEntry>> mediaEntries = entryLookup
                    .Where(kv => IsCroppableImageFormat(kv.Key))
                    .ToList();

                int mediaIdx = 0;
                foreach (KeyValuePair<string, ZipArchiveEntry> kv in mediaEntries)
                {
                    mediaIdx++;
                    int pct = 10 + (int)((mediaIdx / (double)Math.Max(1, mediaEntries.Count)) * 38.0);
                    string mediaPath = kv.Key;
                    string fileName = Path.GetFileName(mediaPath);
                    Report(reportProgress, pct, "正在最佳化圖片：" + fileName);

                    bool isExternal = externallyReferencedMedia.Contains(mediaPath);

                    // Determine if eligible for physical cropping
                    CropRect? cropToApply = null;
                    List<CropRect> rects;
                    if (options.DeleteCroppedImageAreas && !isExternal && mediaCrops.TryGetValue(mediaPath, out rects) && rects.Count > 0)
                    {
                        CropRect first = rects[0];
                        if (first.HasPositiveCrop)
                        {
                            bool allSame = true;
                            for (int i = 1; i < rects.Count; i++)
                            {
                                if (!rects[i].Equals(first))
                                {
                                    allSame = false;
                                    break;
                                }
                            }
                            if (allSame)
                            {
                                cropToApply = first;
                            }
                            else
                            {
                                _logger.LogInfo(string.Format("略過圖片裁剪 {0}：同一圖片在活頁簿中有多種不同的裁剪設定。", fileName));
                            }
                        }
                    }

                    // Determine Target PPI pixel bounds (only if CompressImages & TargetPpi > 0 & displayed size known)
                    int ppiMaxW = 0;
                    int ppiMaxH = 0;
                    if (options.CompressImages && options.TargetPpi > 0 && !isExternal)
                    {
                        long cxEmu, cyEmu;
                        if (maxDisplayWidthEmu.TryGetValue(mediaPath, out cxEmu) && maxDisplayHeightEmu.TryGetValue(mediaPath, out cyEmu))
                        {
                            double wInches = cxEmu / 914400.0;
                            double hInches = cyEmu / 914400.0;
                            double reqW = wInches * options.TargetPpi;
                            double reqH = hInches * options.TargetPpi;

                            // If the image has a crop rect that we are NOT physically cropping, preserve enough pixels for the visible cropped portion
                            if (!cropToApply.HasValue && mediaCrops.TryGetValue(mediaPath, out rects) && rects.Count > 0)
                            {
                                double minVisW = 1.0;
                                double minVisH = 1.0;
                                foreach (CropRect r in rects)
                                {
                                    if (r.HasPositiveCrop)
                                    {
                                        double vw = (100000.0 - r.L - r.R) / 100000.0;
                                        double vh = (100000.0 - r.T - r.B) / 100000.0;
                                        if (vw > 0.05 && vw < minVisW) minVisW = vw;
                                        if (vh > 0.05 && vh < minVisH) minVisH = vh;
                                    }
                                }
                                reqW /= minVisW;
                                reqH /= minVisH;
                            }

                            ppiMaxW = Math.Max(16, (int)Math.Ceiling(reqW));
                            ppiMaxH = Math.Max(16, (int)Math.Ceiling(reqH));
                        }
                    }

                    byte[] originalBytes = ReadEntryBytes(kv.Value, ref totalReadBytes);
                    bool convertedToJpeg;
                    bool wasCropped;
                    byte[] optimizedBytes = OptimizeSingleImage(
                        originalBytes,
                        mediaPath,
                        cropToApply,
                        options.CompressImages,
                        options.ConvertOpaquePngToJpeg && !isExternal,
                        options.JpegQuality,
                        options.MaxImageDimension,
                        ppiMaxW,
                        ppiMaxH,
                        _logger,
                        out wasCropped,
                        out convertedToJpeg);

                    if (optimizedBytes != null && optimizedBytes.Length > 0 && optimizedBytes.Length < originalBytes.Length)
                    {
                        long saved = originalBytes.Length - optimizedBytes.Length;
                        string newEntryPath = mediaPath;

                        if (convertedToJpeg)
                        {
                            newEntryPath = AllocateUniqueJpegPath(mediaPath, existingPaths);
                            existingPaths.Add(newEntryPath);
                            renamedMediaMap[mediaPath] = newEntryPath;
                            result.PngConvertedToJpeg++;
                        }

                        if (wasCropped)
                        {
                            croppedMediaPaths.Add(mediaPath);
                            result.ImagesCropped++;
                            result.CroppedBytesSaved += saved;
                        }
                        else
                        {
                            result.ImagesCompressed++;
                            result.ImageBytesSaved += saved;
                        }

                        optimizedMediaMap[mediaPath] = new OptimizedMedia
                        {
                            NewEntryPath = newEntryPath,
                            Data = optimizedBytes
                        };

                        string tag = wasCropped
                            ? (convertedToJpeg ? "裁剪+轉JPEG" : "刪除裁剪區")
                            : (convertedToJpeg ? "PNG轉JPEG" : "壓縮");
                        _logger.LogInfo(string.Format("圖片 {0} [{1}]：{2} -> {3}（省下 {4}）",
                            fileName, tag, FormatBytes(originalBytes.Length), FormatBytes(optimizedBytes.Length), FormatBytes(saved)));
                    }
                }
            }
            catch (InvalidDataException)
            {
                optimizedMediaMap.Clear();
                croppedMediaPaths.Clear();
                renamedMediaMap.Clear();
                throw;
            }
            catch (Exception ex)
            {
                _logger.LogWarning("最佳化圖片時發生例外，已保留原始圖片：" + ex.Message);
                optimizedMediaMap.Clear();
                croppedMediaPaths.Clear();
                renamedMediaMap.Clear();
            }
        }

        private static string AllocateUniqueJpegPath(string pngMediaPath, HashSet<string> existingPaths)
        {
            string dir = "";
            int lastSlash = pngMediaPath.LastIndexOf('/');
            if (lastSlash >= 0)
            {
                dir = pngMediaPath.Substring(0, lastSlash + 1);
            }
            string baseName = Path.GetFileNameWithoutExtension(pngMediaPath);
            string candidate = dir + baseName + ".jpg";
            if (!existingPaths.Contains(candidate))
            {
                return candidate;
            }
            int counter = 1;
            while (true)
            {
                candidate = string.Format("{0}{1}_c{2}.jpg", dir, baseName, counter);
                if (!existingPaths.Contains(candidate))
                {
                    return candidate;
                }
                counter++;
            }
        }

        private void DeduplicateMedia(
            ZipArchive sourceArchive,
            Dictionary<string, OptimizedMedia> optimizedMediaMap,
            Dictionary<string, string> renamedMediaMap,
            HashSet<string> duplicateMediaToRemove,
            CompressionResult result,
            ref long totalReadBytes)
        {
            try
            {
                Dictionary<string, string> hashToCanonicalPath = new Dictionary<string, string>(StringComparer.Ordinal);
                using (SHA256 sha = SHA256.Create())
                {
                    foreach (ZipArchiveEntry entry in sourceArchive.Entries)
                    {
                        string norm = NormalizeEntryName(entry.FullName);
                        if (!norm.StartsWith("xl/media/", StringComparison.OrdinalIgnoreCase)) continue;
                        if (string.IsNullOrEmpty(entry.Name) && norm.EndsWith("/")) continue;

                        byte[] mediaBytes;
                        string effectivePath;
                        OptimizedMedia optMedia;
                        if (optimizedMediaMap.TryGetValue(norm, out optMedia))
                        {
                            mediaBytes = optMedia.Data;
                            effectivePath = optMedia.NewEntryPath;
                        }
                        else
                        {
                            mediaBytes = ReadEntryBytes(entry, ref totalReadBytes);
                            effectivePath = norm;
                        }

                        byte[] hashBytes = sha.ComputeHash(mediaBytes);
                        string hashHex = BitConverter.ToString(hashBytes).Replace("-", "");

                        string canonicalPath;
                        if (hashToCanonicalPath.TryGetValue(hashHex, out canonicalPath))
                        {
                            duplicateMediaToRemove.Add(norm);
                            renamedMediaMap[norm] = canonicalPath;
                            if (optimizedMediaMap.ContainsKey(norm))
                            {
                                optimizedMediaMap.Remove(norm);
                            }

                            result.DuplicateImagesRemoved++;
                            result.DuplicateImageBytesSaved += mediaBytes.Length;
                            _logger.LogInfo(string.Format("圖片去重：{0} 與 {1} 內容完全相同，已合併共用（省下 {2}）",
                                Path.GetFileName(norm), Path.GetFileName(canonicalPath), FormatBytes(mediaBytes.Length)));
                        }
                        else
                        {
                            hashToCanonicalPath[hashHex] = effectivePath;
                        }
                    }
                }
            }
            catch (InvalidDataException)
            {
                throw;
            }
            catch (Exception ex)
            {
                _logger.LogWarning("檢查重複圖片時發生例外，已略過去重：" + ex.Message);
                duplicateMediaToRemove.Clear();
            }
        }

        private static byte[] UpdateContentTypes(
            byte[] data,
            bool removeCalcChain,
            bool removePrinterAndThumbnail,
            Dictionary<string, string> renamedMediaMap,
            HashSet<string> duplicateMediaToRemove,
            bool minify)
        {
            try
            {
                XDocument doc = LoadSafeXml(data, LoadOptions.None);
                XElement root = doc.Root;
                if (root == null) return data;

                XNamespace ns = root.GetDefaultNamespace();

                if (removeCalcChain)
                {
                    List<XElement> toRemove = root.Elements()
                        .Where(el => el.Name.LocalName == "Override"
                            && el.Attribute("PartName") != null
                            && string.Equals(el.Attribute("PartName").Value, "/xl/calcChain.xml", StringComparison.OrdinalIgnoreCase))
                        .ToList();
                    foreach (XElement el in toRemove) el.Remove();
                }

                if (removePrinterAndThumbnail)
                {
                    List<XElement> toRemove = root.Elements()
                        .Where(el => el.Name.LocalName == "Override"
                            && el.Attribute("PartName") != null
                            && (el.Attribute("PartName").Value.StartsWith("/xl/printerSettings/", StringComparison.OrdinalIgnoreCase)
                                || el.Attribute("PartName").Value.StartsWith("/docProps/thumbnail.", StringComparison.OrdinalIgnoreCase)))
                        .ToList();
                    foreach (XElement el in toRemove) el.Remove();
                }

                if (duplicateMediaToRemove != null && duplicateMediaToRemove.Count > 0)
                {
                    List<XElement> dupOverrides = root.Elements()
                        .Where(el => el.Name.LocalName == "Override"
                            && el.Attribute("PartName") != null
                            && duplicateMediaToRemove.Contains(el.Attribute("PartName").Value.TrimStart('/')))
                        .ToList();
                    foreach (XElement el in dupOverrides) el.Remove();
                }

                if (renamedMediaMap != null && renamedMediaMap.Count > 0)
                {
                    bool hasJpgDefault = root.Elements()
                        .Any(el => el.Name.LocalName == "Default"
                            && el.Attribute("Extension") != null
                            && string.Equals(el.Attribute("Extension").Value, "jpg", StringComparison.OrdinalIgnoreCase));

                    if (!hasJpgDefault && renamedMediaMap.Values.Any(v => v.EndsWith(".jpg", StringComparison.OrdinalIgnoreCase)))
                    {
                        XElement jpgDefault = new XElement(ns + "Default",
                            new XAttribute("Extension", "jpg"),
                            new XAttribute("ContentType", "image/jpeg"));
                        root.AddFirst(jpgDefault);
                    }

                    // Also update any explicit <Override PartName="/xl/media/xxx.png" .../> if present
                    foreach (XElement ov in root.Elements().Where(el => el.Name.LocalName == "Override"))
                    {
                        XAttribute partAttr = ov.Attribute("PartName");
                        if (partAttr == null) continue;
                        string normPart = partAttr.Value.TrimStart('/');
                        if (duplicateMediaToRemove != null && duplicateMediaToRemove.Contains(normPart)) continue;

                        string newPath;
                        if (renamedMediaMap.TryGetValue(normPart, out newPath))
                        {
                            partAttr.Value = "/" + newPath;
                            XAttribute ctAttr = ov.Attribute("ContentType");
                            if (ctAttr != null && newPath.EndsWith(".jpg", StringComparison.OrdinalIgnoreCase))
                            {
                                ctAttr.Value = "image/jpeg";
                            }
                        }
                    }
                }

                return SaveXDocument(doc, minify);
            }
            catch
            {
                return data;
            }
        }

        private static byte[] RemovePrinterAndThumbnailFromRels(byte[] data, bool minify)
        {
            try
            {
                XDocument doc = LoadSafeXml(data, LoadOptions.None);
                if (doc.Root == null) return null;

                List<XElement> toRemove = doc.Root.Elements()
                    .Where(el => el.Name.LocalName == "Relationship"
                        && el.Attribute("Target") != null
                        && (el.Attribute("Target").Value.IndexOf("printerSettings/", StringComparison.OrdinalIgnoreCase) >= 0
                            || el.Attribute("Target").Value.IndexOf("docProps/thumbnail.", StringComparison.OrdinalIgnoreCase) >= 0))
                    .ToList();

                if (toRemove.Count == 0) return null;
                foreach (XElement el in toRemove) el.Remove();
                return SaveXDocument(doc, minify);
            }
            catch
            {
                return null;
            }
        }

        private static byte[] UpdateRelsTargets(byte[] data, string ownerPartPath, Dictionary<string, string> renamedMediaMap, bool minify)
        {
            try
            {
                XDocument doc = LoadSafeXml(data, LoadOptions.None);
                if (doc.Root == null) return null;

                    bool modified = false;
                    foreach (XElement rel in doc.Root.Elements().Where(e => e.Name.LocalName == "Relationship"))
                    {
                        XAttribute targetAttr = rel.Attribute("Target");
                        XAttribute modeAttr = rel.Attribute("TargetMode");
                        if (targetAttr == null) continue;
                        if (modeAttr != null && string.Equals(modeAttr.Value, "External", StringComparison.OrdinalIgnoreCase)) continue;

                        string resolved = ResolveRelativeZipPath(ownerPartPath, targetAttr.Value);
                        string newResolved;
                        if (renamedMediaMap.TryGetValue(resolved, out newResolved))
                        {
                            string oldTarget = targetAttr.Value;
                            string newFileName = Path.GetFileName(newResolved);
                            int slashIdx = oldTarget.LastIndexOf('/');
                            targetAttr.Value = slashIdx >= 0
                                ? (oldTarget.Substring(0, slashIdx + 1) + newFileName)
                                : newFileName;
                            modified = true;
                        }
                    }

                    if (!modified && !minify) return null;
                    return SaveXDocument(doc, minify);
            }
            catch
            {
                return null;
            }
        }

        private static string GetOwnerPathFromRelsPath(string relsPath)
        {
            int idx = relsPath.IndexOf("/_rels/", StringComparison.OrdinalIgnoreCase);
            if (idx < 0)
            {
                return "";
            }
            string dir = relsPath.Substring(0, idx);
            string file = relsPath.Substring(idx + "/_rels/".Length);
            if (file.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
            {
                file = file.Substring(0, file.Length - ".rels".Length);
            }
            return string.IsNullOrEmpty(dir) ? file : (dir + "/" + file);
        }

        private static Dictionary<string, string> ParseRelsEntry(ZipArchiveEntry relsEntry, string ownerPartPath, ref long totalReadBytes)
        {
            Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                byte[] data = ReadEntryBytes(relsEntry, ref totalReadBytes);
                XDocument doc = LoadSafeXml(data, LoadOptions.None);
                if (doc.Root == null) return map;

                foreach (XElement rel in doc.Root.Elements().Where(e => e.Name.LocalName == "Relationship"))
                {
                    XAttribute idAttr = rel.Attribute("Id");
                    XAttribute targetAttr = rel.Attribute("Target");
                    XAttribute modeAttr = rel.Attribute("TargetMode");
                    if (idAttr == null || targetAttr == null) continue;
                    if (modeAttr != null && string.Equals(modeAttr.Value, "External", StringComparison.OrdinalIgnoreCase)) continue;

                    map[idAttr.Value] = ResolveRelativeZipPath(ownerPartPath, targetAttr.Value);
                }
            }
            catch (InvalidDataException)
            {
                throw;
            }
            catch
            {
            }
            return map;
        }

        private static int ParseIntAttr(XElement el, string attrName)
        {
            XAttribute attr = el.Attribute(attrName);
            if (attr == null) return 0;
            int val;
            return int.TryParse(attr.Value, out val) ? val : 0;
        }

        private static long ParseLongAttr(XElement el, string attrName)
        {
            XAttribute attr = el.Attribute(attrName);
            if (attr == null) return 0;
            long val;
            return long.TryParse(attr.Value, out val) ? val : 0;
        }

        private static byte[] StripAppliedCropRectsFromDrawing(
            byte[] data,
            Dictionary<string, string> rels,
            HashSet<string> croppedMediaPaths,
            bool minify)
        {
            try
            {
                XDocument doc = LoadSafeXml(data, LoadOptions.None);
                if (doc.Root == null) return null;

                bool modified = false;
                foreach (XElement blipFill in doc.Descendants().Where(el => el.Name.LocalName == "blipFill"))
                {
                    XElement blip = blipFill.Elements().FirstOrDefault(el => el.Name.LocalName == "blip");
                    if (blip == null) continue;

                    XAttribute embedAttr = blip.Attributes().FirstOrDefault(a => a.Name.LocalName == "embed");
                    if (embedAttr == null) continue;

                    string mediaPath;
                    if (!rels.TryGetValue(embedAttr.Value, out mediaPath)) continue;
                    if (!croppedMediaPaths.Contains(mediaPath)) continue;

                    XElement srcRect = blipFill.Elements().FirstOrDefault(el => el.Name.LocalName == "srcRect");
                    if (srcRect != null)
                    {
                        srcRect.Remove();
                        modified = true;
                    }
                }

                if (!modified && !minify) return null;
                return SaveXDocument(doc, minify);
            }
            catch
            {
                return null;
            }
        }

        private static bool HasTransparency(Bitmap bmp)
        {
            if (!Image.IsAlphaPixelFormat(bmp.PixelFormat))
            {
                return false;
            }

            Rectangle rect = new Rectangle(0, 0, bmp.Width, bmp.Height);
            BitmapData bd = bmp.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try
            {
                int totalBytes = Math.Abs(bd.Stride) * bd.Height;
                byte[] pixels = new byte[totalBytes];
                Marshal.Copy(bd.Scan0, pixels, 0, totalBytes);
                for (int i = 3; i < totalBytes; i += 4)
                {
                    if (pixels[i] < 250)
                    {
                        return true;
                    }
                }
                return false;
            }
            finally
            {
                bmp.UnlockBits(bd);
            }
        }

        private static byte[] OptimizeSingleImage(
            byte[] data,
            string entryName,
            CropRect? cropOpt,
            bool compressImages,
            bool convertOpaquePngToJpeg,
            int jpegQuality,
            int maxDimension,
            int ppiMaxW,
            int ppiMaxH,
            AppLogger logger,
            out bool wasCropped,
            out bool convertedToJpeg)
        {
            wasCropped = false;
            convertedToJpeg = false;

            try
            {
                string ext = Path.GetExtension(entryName).ToLowerInvariant();
                using (MemoryStream inputMs = new MemoryStream(data))
                using (Image original = Image.FromStream(inputMs, true, false))
                {
                    int origW = original.Width;
                    int origH = original.Height;

                    if (origW <= 0 || origH <= 0
                        || origW > MaxImagePixelDimension
                        || origH > MaxImagePixelDimension
                        || (long)origW * origH > MaxImageTotalPixels)
                    {
                        if (logger != null)
                        {
                            logger.LogWarning(string.Format("略過異常超大尺寸圖片 {0} ({1}x{2})，以防止記憶體耗盡。",
                                Path.GetFileName(entryName), origW, origH));
                        }
                        return null;
                    }

                    int cropX = 0;
                    int cropY = 0;
                    int cropW = origW;
                    int cropH = origH;

                    if (cropOpt.HasValue && cropOpt.Value.HasPositiveCrop)
                    {
                        CropRect crop = cropOpt.Value;
                        cropX = (int)Math.Round(origW * (crop.L / 100000.0));
                        cropY = (int)Math.Round(origH * (crop.T / 100000.0));
                        cropW = (int)Math.Round(origW * ((100000.0 - crop.L - crop.R) / 100000.0));
                        cropH = (int)Math.Round(origH * ((100000.0 - crop.T - crop.B) / 100000.0));

                        cropX = Math.Max(0, Math.Min(origW - 1, cropX));
                        cropY = Math.Max(0, Math.Min(origH - 1, cropY));
                        cropW = Math.Max(1, Math.Min(origW - cropX, cropW));
                        cropH = Math.Max(1, Math.Min(origH - cropY, cropH));
                        wasCropped = (cropX > 0 || cropY > 0 || cropW < origW || cropH < origH);
                    }

                    int targetW = cropW;
                    int targetH = cropH;

                    if (compressImages)
                    {
                        // 1. Apply Target PPI bound (preserve aspect ratio, never upscale)
                        if (ppiMaxW > 0 && ppiMaxH > 0 && (targetW > ppiMaxW || targetH > ppiMaxH))
                        {
                            double ppiRatio = Math.Min((double)ppiMaxW / targetW, (double)ppiMaxH / targetH);
                            if (ppiRatio < 1.0)
                            {
                                targetW = Math.Max(1, (int)Math.Round(targetW * ppiRatio));
                                targetH = Math.Max(1, (int)Math.Round(targetH * ppiRatio));
                            }
                        }

                        // 2. Apply MaxImageDimension bound
                        if (maxDimension > 0 && (targetW > maxDimension || targetH > maxDimension))
                        {
                            double ratio = Math.Min((double)maxDimension / targetW, (double)maxDimension / targetH);
                            targetW = Math.Max(1, (int)Math.Round(targetW * ratio));
                            targetH = Math.Max(1, (int)Math.Round(targetH * ratio));
                        }
                    }

                    bool resized = (targetW != cropW || targetH != cropH);

                    // Check if opaque PNG can be converted to JPEG
                    bool tryPngToJpeg = false;
                    if (compressImages && convertOpaquePngToJpeg && ext == ".png")
                    {
                        using (Bitmap checkBmp = new Bitmap(original))
                        {
                            tryPngToJpeg = !HasTransparency(checkBmp);
                        }
                    }

                    // If nothing will change on a PNG/BMP/GIF, skip work early
                    if (!wasCropped && !resized && !tryPngToJpeg && ext != ".jpg" && ext != ".jpeg")
                    {
                        return null;
                    }
                    if (!wasCropped && !compressImages)
                    {
                        return null;
                    }

                    using (Bitmap bmp = new Bitmap(targetW, targetH))
                    {
                        bmp.SetResolution(original.HorizontalResolution, original.VerticalResolution);
                        using (Graphics g = Graphics.FromImage(bmp))
                        {
                            g.CompositingQuality = CompositingQuality.HighQuality;
                            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                            g.SmoothingMode = SmoothingMode.HighQuality;
                            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                            g.DrawImage(
                                original,
                                new Rectangle(0, 0, targetW, targetH),
                                new Rectangle(cropX, cropY, cropW, cropH),
                                GraphicsUnit.Pixel);
                        }

                        // Encode in original format (or JPEG if PNG->JPEG is smaller)
                        byte[] nativeBytes = EncodeBitmap(bmp, ext, compressImages ? jpegQuality : 90);

                        if (tryPngToJpeg)
                        {
                            byte[] jpegBytes = EncodeBitmap(bmp, ".jpg", jpegQuality);
                            if (jpegBytes != null && (nativeBytes == null || jpegBytes.Length < nativeBytes.Length))
                            {
                                convertedToJpeg = true;
                                return jpegBytes;
                            }
                        }

                        return nativeBytes;
                    }
                }
            }
            catch
            {
                wasCropped = false;
                convertedToJpeg = false;
                return null;
            }
        }

        private static byte[] EncodeBitmap(Bitmap bmp, string ext, int jpegQuality)
        {
            using (MemoryStream outputMs = new MemoryStream())
            {
                if (ext == ".jpg" || ext == ".jpeg")
                {
                    ImageCodecInfo jpegCodec = GetEncoder(ImageFormat.Jpeg);
                    if (jpegCodec == null) return null;

                    using (EncoderParameters encParams = new EncoderParameters(1))
                    {
                        long q = Math.Max(30, Math.Min(95, jpegQuality));
                        encParams.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, q);
                        bmp.Save(outputMs, jpegCodec, encParams);
                    }
                }
                else if (ext == ".png")
                {
                    bmp.Save(outputMs, ImageFormat.Png);
                }
                else if (ext == ".bmp")
                {
                    bmp.Save(outputMs, ImageFormat.Bmp);
                }
                else if (ext == ".gif")
                {
                    bmp.Save(outputMs, ImageFormat.Gif);
                }
                else
                {
                    return null;
                }

                return outputMs.ToArray();
            }
        }

        private static ImageCodecInfo GetEncoder(ImageFormat format)
        {
            ImageCodecInfo[] codecs = ImageCodecInfo.GetImageDecoders();
            foreach (ImageCodecInfo codec in codecs)
            {
                if (codec.FormatID == format.Guid)
                {
                    return codec;
                }
            }
            return null;
        }
    }
}
